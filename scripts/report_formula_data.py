import json


def unique_count(cell_range, label, suffix="s", stem=None):
    stem = stem or label
    return (
        f'=LET(n,IFERROR(ROWS(UNIQUE(FILTER({cell_range},{cell_range}<>""))),0),'
        f'n&" {stem}"&IF(n=1,"","{suffix}"))'
    )


def sum_for_keys(sum_name, key_names):
    tests = "*".join(
        f"({key_name}=INDEX(rowItem,1,{idx + 1}))"
        for idx, key_name in enumerate(key_names)
    )
    return f"BYROW(groupKeys,LAMBDA(rowItem,SUM(FILTER(IFERROR({sum_name},0),{tests},0))))"


def grouped_formula(key_ranges, sum_ranges, include, header=None, order_by=None, nonzero_cols=None):
    definitions = []
    key_names = []
    for idx, rng in enumerate(key_ranges, 1):
        name = f"key{chr(64 + idx)}"
        key_names.append(name)
        definitions.append(f"{name},{rng}")

    sum_names = []
    for idx, rng in enumerate(sum_ranges, 1):
        name = f"sum{chr(64 + idx)}"
        sum_names.append(name)
        definitions.append(f"{name},{rng}")

    definitions.append(f"includeRows,{include}")
    definitions.append(f"groupKeys,UNIQUE(FILTER(HSTACK({','.join(key_names)}),includeRows))")
    nonzero_cols = nonzero_cols or [1]
    clean_tests = "*".join(
        f'(CHOOSECOLS(groupKeys,{col})<>"")*(CHOOSECOLS(groupKeys,{col})<>0)'
        for col in nonzero_cols
    )
    definitions.append(f"cleanKeys,FILTER(groupKeys,{clean_tests})")
    sums = ",".join(sum_for_keys(sum_name, key_names) for sum_name in sum_names)
    definitions.append(f"groupBody,HSTACK(cleanKeys,{sums.replace('groupKeys', 'cleanKeys')})")

    result = "groupBody"
    if order_by:
        args = []
        for col, direction in order_by:
            args.append(f"CHOOSECOLS(groupBody,{col})")
            args.append(str(direction))
        result = f"SORTBY(groupBody,{','.join(args)})"

    output = f"VSTACK({header},{result})" if header else result
    return f'=IFERROR(LET({",".join(definitions)},{output}),"")'


def formula_items():
    labels = {
        "A4": unique_count("A$6:A502", "Resource"),
        "D4": unique_count("D$6:D502", "Overhead"),
        "F4": unique_count("F$6:F502", "Team"),
        "K4": unique_count("K$6:K502", "Release"),
        "O4": unique_count("O$6:O502", "Component"),
        "P4": unique_count("P$6:P502", "Release"),
        "Q4": unique_count("Q$6:Q502", "Priority", "ies", "Priorit"),
        "T4": unique_count("T$6:T502", "Component"),
        "U4": unique_count("U$6:U502", "Release"),
        "V4": unique_count("V$6:V502", "Phase"),
        "Y4": unique_count("Y$6:Y502", "Component"),
        "Z4": unique_count("Z$6:Z502", "Release"),
        "AA4": unique_count("AA$6:AA502", "Epic"),
        "AD4": unique_count("AD$6:AD502", "Component"),
        "AE4": unique_count("AE$6:AE502", "Release"),
        "AF4": unique_count("AF$6:AF502", "Epic"),
        "AG4": unique_count("AG$6:AG502", "Story", "ies", "Stor"),
        "AH4": unique_count("AH$6:AH502", "Level"),
        "AL4": unique_count("AL$6:AL502", "Component"),
        "AM4": unique_count("AM$6:AM502", "Release"),
        "AN4": unique_count("AN$6:AN502", "Phase"),
        "AO4": unique_count("AO$6:AO502", "Epic"),
        "AP4": unique_count("AP$6:AP502", "Level"),
    }

    items = [
        {"sheet": "Reports", "cell": cell, "formula": formula}
        for cell, formula in labels.items()
    ]

    task_or_hours = '(((LEN(Contingencies!$G$5:$G$502&"")>0)*(Contingencies!$G$5:$G$502<>0))+(IFERROR(Contingencies!$AJ$5:$AJ$502,0)<>0))>0'
    deliver = f"({task_or_hours})*(Contingencies!$C$5:$C$502=\"Deliver\")"

    items.extend(
        [
            {
                "sheet": "Reports",
                "clear": "A5:C502",
                "cell": "A5",
                "formula": grouped_formula(
                    ["Contingencies!$K$5:$K$502"],
                    ["Contingencies!$T$5:$T$502", "Contingencies!$U$5:$U$502"],
                    "Contingencies!$T$5:$T$502<>0",
                    '{"","sum ","sum "}',
                ),
            },
            {
                "sheet": "Reports",
                "clear": "K5:N502",
                "cell": "K5",
                "formula": grouped_formula(
                    ["Contingencies!$A$5:$A$502", "Contingencies!$L$5:$L$502"],
                    ["Contingencies!$AJ$5:$AJ$502", "Contingencies!$AK$5:$AK$502"],
                    task_or_hours,
                    '{"","","sum ","sum "}',
                    nonzero_cols=[1, 2],
                ),
            },
            {
                "sheet": "Reports",
                "clear": "O5:S502",
                "cell": "O5",
                "formula": grouped_formula(
                    ["Contingencies!$A$5:$A$502", "Contingencies!$B$5:$B$502", "Contingencies!$J$5:$J$502"],
                    ["Contingencies!$AJ$5:$AJ$502", "Contingencies!$AK$5:$AK$502"],
                    task_or_hours,
                    '{"","","","sum ","sum "}',
                ),
            },
            {
                "sheet": "Reports",
                "clear": "T5:X502",
                "cell": "T5",
                "formula": grouped_formula(
                    ["Contingencies!$A$5:$A$502", "Contingencies!$B$5:$B$502", "Contingencies!$C$5:$C$502"],
                    ["Contingencies!$AJ$5:$AJ$502", "Contingencies!$AK$5:$AK$502"],
                    task_or_hours,
                    '{"","","","sum ","sum "}',
                    order_by=[(2, 1), (3, -1)],
                ),
            },
            {
                "sheet": "Reports",
                "clear": "Y5:AC502",
                "cell": "Y5",
                "formula": grouped_formula(
                    ["Contingencies!$A$5:$A$502", "Contingencies!$B$5:$B$502", "Contingencies!$E$5:$E$502"],
                    ["Contingencies!$AJ$5:$AJ$502", "Contingencies!$AK$5:$AK$502"],
                    task_or_hours,
                    '{"","","","sum ","sum "}',
                    order_by=[(2, 1), (3, 1)],
                ),
            },
            {
                "sheet": "Reports",
                "clear": "AD5:AK502",
                "cell": "AD5",
                "formula": grouped_formula(
                    [
                        "Contingencies!$A$5:$A$502",
                        "Contingencies!$B$5:$B$502",
                        "Contingencies!$E$5:$E$502",
                        "Contingencies!$F$5:$F$502",
                        "Contingencies!$D$5:$D$502",
                        "Contingencies!$I$5:$I$502",
                    ],
                    ["Contingencies!$AJ$5:$AJ$502", "Contingencies!$AK$5:$AK$502"],
                    task_or_hours,
                    '{"","","","","","","sum ","sum "}',
                    order_by=[(2, 1), (3, 1), (4, 1)],
                ),
            },
            {
                "sheet": "Reports",
                "clear": "AL5:AR502",
                "cell": "AL5",
                "formula": grouped_formula(
                    [
                        "Contingencies!$A$5:$A$502",
                        "Contingencies!$B$5:$B$502",
                        "Contingencies!$C$5:$C$502",
                        "Contingencies!$E$5:$E$502",
                        "Contingencies!$D$5:$D$502",
                    ],
                    ["Contingencies!$AJ$5:$AJ$502", "Contingencies!$AK$5:$AK$502"],
                    deliver,
                    '{"","","","","","sum ","sum "}',
                    order_by=[(2, 1), (4, 1)],
                ),
            },
            {
                "sheet": "Reports",
                "clear": "F11:H502",
                "cell": "F11",
                "formula": grouped_formula(
                    ["Contingencies!$L$5:$L$502"],
                    ["Contingencies!$T$5:$T$502", "Contingencies!$U$5:$U$502"],
                    '(Contingencies!$L$5:$L$502<>"")*(Contingencies!$L$5:$L$502<>"CAPS")*(Contingencies!$L$5:$L$502<>"DESIGN")*(Contingencies!$L$5:$L$502<>"DEV")*(Contingencies!$L$5:$L$502<>"PRODUCT")*(Contingencies!$L$5:$L$502<>"QA")',
                ),
            },
            {
                "sheet": "WIP-Jira Importer",
                "clear": "A16:H2511",
                "cell": "A16",
                "formula": '=IFERROR(FILTER(HSTACK(Contingencies!$A$5:$A$2511,Contingencies!$B$5:$B$2511,Contingencies!$E$5:$E$2511,Contingencies!$F$5:$F$2511,Contingencies!$G$5:$G$2511,Contingencies!$H$5:$H$2511,Contingencies!$T$5:$T$2511,Contingencies!$K$5:$K$2511),(((LEN(Contingencies!$G$5:$G$2511&"")>0)*(Contingencies!$G$5:$G$2511<>0))+(IFERROR(Contingencies!$T$5:$T$2511,0)<>0))>0),"")',
            },
        ]
    )
    return items


if __name__ == "__main__":
    print(json.dumps(formula_items()))
