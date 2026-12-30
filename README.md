# Cloud Cost Model: does leaving old IT save money?

An Excel workbook, in Nigerian naira, that compares keeping old IT systems with moving to digital or cloud ones. It covers five years and includes costs that are easy to miss, such as diesel, cooling and staff time lost to manual workarounds.

**The sample figures are made up to show how the model works. They do not come from any company.**

![Dashboard with the sample figures](docs/images/dashboard.png)

## Result with the sample figures

Old systems cost ₦933 million a year. Digital ones cost ₦506 million a year, plus ₦158 million once to set up. Over five years that is ₦4,665 million against ₦2,688 million, a cost reduction of 42.4%.

| Five years | Net gain | ROI | Payback |
| --- | --- | --- | --- |
| **All cost lines (main result)** | ₦1,977 million | 1,251% | 4.4 months |
| Leaving out hidden costs | ₦1,157 million | 732% | 7.2 months |
| Adding extra benefits | ₦2,927 million | 1,853% | 3.1 months |

- **Net gain** is the old cost, minus the digital cost, minus the setup cost. The last row also adds extra benefits.
- **ROI** is the net gain divided by what was invested, which here means the one-time setup cost. Running costs are not part of the investment, because they replace the old running costs. The percentages are large because the sample setup cost is small next to the yearly saving. Test that figure first.
- **Hidden costs** are mostly estimates, such as staff time and lost revenue, so the second row shows the result without them.
- **Extra benefits** are softer estimates, such as faster launches, that no cost line covers. Treat the last row as the hopeful case.

## Use it

1. Open `Enhanced_Cost_Benefit_Analysis_Naira_WITH_SAMPLES.xlsx` to see a filled example.
2. Open `Enhanced_Cost_Benefit_Analysis_Naira.xlsx` and enter your own figures.
3. Read `GUIDE.md` for what goes in each column.

The workbook has four linked sheets: a dashboard with four charts, 27 cost lines, 14 benefits, and the analysis.

## Build it from code

Needs Python 3.

```bash
pip install -r requirements.txt
python3 build.py                      # makes both workbooks again
python3 -m unittest discover tests    # checks them
```

`build.py` overwrites both workbooks in this folder. To keep yours, give it another folder: `python3 build.py my_folder`.

| File | Job |
| --- | --- |
| `create_enhanced_hybrid_model.py` | Makes the empty workbook |
| `add_enhanced_samples.py` | Adds the sample figures |
| `add_visualization_dashboard.py` | Adds the dashboard and charts |
| `formula_values.py` | Works out each formula, so previews show results |
| `tests/test_model.py` | Rebuilds the workbooks and compares them with separate sums |

## Limits

- Costs and benefits are the same every year. There is no inflation, exchange rate change or discounting.
- The full saving starts on the first day of Year 1, and all setup is paid before then. A real move is slower.
- Which benefits are already covered by a cost line is a judgement. You can change it on the benefits sheet.

## Correction to earlier versions

Earlier versions reported an ROI of 160.6%. That figure was wrong, and the workbook itself showed -12.9%. [docs/history](docs/history/README.md) explains why and keeps the old files.
