# Green Strategy or AI Boom?
**Testing what really drove Schneider Electric's revenue, 2015–2025**

Himanshu Rai · Roll No. XW013-25 · IIM Ranchi EMBA 2025–27
Working with AI project for *Competing in a Responsible World: Strategy, Innovation and AI* (Prof. Sagnika Datta)

**[Open the live dashboard](https://codeopsdynamics.github.io/schneider-esg-vs-ai-boom/)** · [Read the report](report/Himanshu_Rai_XW013-25_WAI_Report_Schneider_Electric.pdf) · [Annexures](report/Himanshu_Rai_XW013-25_WAI_Annexures.pdf)

![Dashboard](docs/dashboard.png)

## The answer in three numbers
| Test | Result | Meaning |
|---|---|---|
| ESG share against revenue, yearly changes | r = −0.45, or +0.09 without 2020 | No visible link, although levels show +0.84 |
| Speed-up in organic growth after 2020 | Schneider +9.3 points a year, two rivals +8.8 | Rivals shared 62% to 95% of it, across five year splits |
| First half of 2026 | Growth 14.0%, ESG share flat at 75% | Sustainable sales grew only as fast as the rest |

ESG is built into what Schneider sells, but public evidence cannot show that it drove the growth. With so few data points, the right reading is "not shown", not "disproved".

## What is here
| Folder | Contents |
|---|---|
| `index.html` | The interactive dashboard. It also works offline in any browser |
| `report/` | 12-page report, annexures with the prompt logbook, [Gemini's answer](report/Himanshu_Rai_XW013-25_Gemini_response.pdf) and [Gemini's critique of the draft](report/Himanshu_Rai_XW013-25_Gemini_critique.pdf) |
| `data/` | Workbook with 62 linked sources and live formulas, plus the dashboard's data files |
| `code/` | `analysis.py` runs every test and draws the figures; `build_dataset.py` builds the workbook |
| `slides/` | 10-slide summary with a closing slide |

## Run the analysis
```bash
pip install -r requirements.txt
cd code
python analysis.py
```
The results print as JSON and the figures are saved in `code/fig/`. `build_dataset.py` rewrites the workbook in `data/`; if you run it, open and save the file once in Excel so that its formulas are calculated.

## Use of AI
Claude (Anthropic) was used for research, code, the dashboard and drafting. Google Gemini was asked the same question as a challenge, and later asked to criticise the draft. Both answers were checked against company filings. Prompts, outputs, errors and corrections are in Annexure B.

## Limits
The sample is small, most ESG data are self-reported, and two rivals are a rough control group, not an experiment. The 2030 figures are scenarios, not forecasts.
