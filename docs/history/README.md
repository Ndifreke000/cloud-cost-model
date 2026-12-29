# Old files, kept for history

Do not use these for decisions. The current workbooks and guide are in the main folder.

| File | What it is |
| --- | --- |
| `Enhanced_Cost_Benefit_Analysis_Naira.xlsx` | First empty workbook |
| `Enhanced_Cost_Benefit_Analysis_Naira_WITH_SAMPLES.xlsx` | First workbook with sample figures |
| `USER_GUIDE.txt` | First guide to that workbook |
| `NIGERIAN_USER_GUIDE.txt` | Guide to an older, simpler workbook that was never in this repo |
| `Copy of ACE_Cost_Baseline_Template.xlsx` | Reference template that inspired the cost sections. Its row labels and totals are out of line with each other |

## What was wrong

The sample inputs have not changed. In millions of naira over five years: old systems 4,665, digital with setup 2,688, listed benefits 2,340.

| Where | Sum | ROI |
| --- | --- | --- |
| Old README and script | (4,665 + 2,340 - 2,688) / 2,688 | 160.6% |
| Old workbook | (2,340 - 2,688) / 2,688 | -12.9% |
| Now, main result | (4,665 - 2,688) / 158 | 1,251.3% |

1. **The workbook left out the old cost.** Its net saving was benefits minus digital cost, so the money no longer spent on old systems never counted. The script did count it.
2. **The yearly rows made a different mistake.** They subtracted the old cost as if you still paid it after the move, so the cumulative line fell to -5,013 million by Year 5.
3. **Savings were counted twice.** Nine of the 14 benefits, worth 278 million a year, repeat savings that the cost lines already show. Six match a cost line exactly: downtime 40, power 30, generator 45, cooling 23, manual workarounds 50 and physical security 15. Three match loosely: maintenance 35 against 10, data quality 25 against 22, disaster recovery 15 against 8. The model now leaves out all nine. The other five, worth 190 million a year, are shown as a separate result.
4. **ROI divided by the wrong amount.** It used all digital spending, including yearly running costs. It now uses the setup cost, which is the money invested to get the saving. With the old divisor and no double counting it would be 73.5%.
5. **Two dashboard links pointed at empty rows.** Professional services and people costs were missing from the pie chart. The ROI was also shown as naira.

The new ROI is higher than the old one only because it is divided by a smaller amount. The net gain fell from 4,317 to 1,977 million.
