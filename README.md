# QA Defect Report Analyzer

Two Excel exports can contain the same bug report. Counting every row inflates the number of defects, while dropping duplicates can obscure how many reports testers submitted. This Python CLI supports both counts and checks the results against the source spreadsheets.

## Project requirements

- Import two Excel exports into separate MongoDB collections. Normalize owner names, build dates, and yes/no flags.
- Find reports by tester or build date, list blockers, and narrow the list to repeatable blockers.
- Identify testers who submitted reports on other builds but skipped a selected date.
- Export query results to text and tester reports to CSV. Keep duplicate rows on request.

## Run the sample

Use Python 3.14 and a running MongoDB server. The default connection is `localhost:27017`. Set `MONGO_URI` in your shell to use another server. Start with empty `test` and `test2` collections in the `qa_defect_demo` database.

```sh
python -m pip install -r requirements.txt
python create_sample.py
python main.py --db
python main.py --user "Tester A" --blocker --repeatable --build 3/12/24 --notbuild 3/18/24
python verify_answers.py
```

[create_sample.py](create_sample.py) generates five synthetic reports across two workbooks, including one shared row. Run `--db` once per dataset because each import appends records. Run queries again without `--db`.

## Expected results

| Query | Expected result | Output |
| --- | --- | --- |
| `--user "Tester A"` | 2 distinct reports | `users.csv` and `users.txt` |
| `--blocker --repeatable` | 2 repeatable blockers | `repeatable_blocker.txt` |
| `--build 3/12/24` | 2 unique reports | `build.txt` |
| `--notbuild 3/18/24` | Only Tester B | `notbuild.txt` |

## Check duplicate handling

```sh
python main.py --build 3/12/24 --keepdups
python verify_answers.py
```

The count in `build.txt` should rise from **2 to 3**. The login defect appears in both exports. The list of testers who skipped March 18 should stay the same.

[verify_answers.py](verify_answers.py) reads Excel independently, checks both MongoDB collections, and compares the two date reports with the spreadsheet results. Look for `OVERALL: PASS` in `verify_results.txt`. The verifier compares category, test case, expected result, actual result, and owner. The main query compares all fields except MongoDB's record ID. Reports that differ only in fields like test number can therefore trigger a discrepancy.
