# Third-party financial model templates used in tests

Three publicly downloadable Excel models are committed under `tests/fixtures/public_templates/`.
Each comes from a GitHub repository whose `LICENSE` file is the MIT License, which permits
redistribution provided the copyright notice and permission notice are kept. Copies of those
license files are in `licenses/`. The workbooks are unmodified byte-for-byte copies of the
files at the commits below. Licences were checked by reading the license page on 25 Dec 2026 (IST).

| File in this repo | What it is | Source | Source commit | Licence |
| --- | --- | --- | --- | --- |
| `catherman_pg_three_statement_dcf.xlsx` | Three-statement model (historical + forecast income statement, balance sheet, cash flow) with DCF, WACC, beta and comps sheets for Procter & Gamble 2019–2021. Original name `Financial_Models.xlsx`. | https://github.com/catherman/Financial-Model-Analysis/blob/main/Financial_Models.xlsx | `b9a06e8433a730b9644aa532bc232e2103a003f1` | MIT, Copyright (c) 2024 M Catherman. Licence page: https://github.com/catherman/Financial-Model-Analysis/blob/main/LICENSE |
| `abdullahsxd_lbo_model.xlsx` | Leveraged buyout model: sources & uses, debt schedule, returns, checks. Original name `LBO/LBO_Model__Formatted.xlsx`. | https://github.com/abdullahsxd/financial-modelling-templates/blob/main/LBO/LBO_Model__Formatted.xlsx | `5f1e0b306206945affe573159167337501f5b9e7` | MIT, Copyright (c) 2026 abdullahsxd. Licence page: https://github.com/abdullahsxd/financial-modelling-templates/blob/main/LICENSE |
| `abdullahsxd_three_statement_dcf.xlsx` | Linked three-statement model with a DCF tab and a checks tab. Original name `Three-Statement-Financial-Model/Three-Statement-Financial-Model_Formatted.xlsx`. | https://github.com/abdullahsxd/financial-modelling-templates/blob/main/Three-Statement-Financial-Model/Three-Statement-Financial-Model_Formatted.xlsx | `5f1e0b306206945affe573159167337501f5b9e7` | MIT, Copyright (c) 2026 abdullahsxd. Licence page: https://github.com/abdullahsxd/financial-modelling-templates/blob/main/LICENSE |

SHA-256 of the committed copies:

```
98e26f56b258444d2ac06830f769174dc93f443268c570392a68cd66ba06eb34  catherman_pg_three_statement_dcf.xlsx
d73b6685280faf1a5ed782ed4cefff5a256e03ffb327fb31fd605d36b7051d11  abdullahsxd_lbo_model.xlsx
7e809ee0f8426fbfdd167bf949a81dcdf36b7ad42c3e523060416ecd6b764298  abdullahsxd_three_statement_dcf.xlsx
```

## Licence text

Both source repositories carry the same MIT text, differing only in the copyright line.
Full copies: [`licenses/catherman_Financial-Model-Analysis_MIT.txt`](public_templates/licenses/catherman_Financial-Model-Analysis_MIT.txt),
[`licenses/abdullahsxd_financial-modelling-templates_MIT.txt`](public_templates/licenses/abdullahsxd_financial-modelling-templates_MIT.txt).

> MIT License
>
> Copyright (c) 2024 M Catherman
> Copyright (c) 2026 abdullahsxd
>
> Permission is hereby granted, free of charge, to any person obtaining a copy
> of this software and associated documentation files (the "Software"), to deal
> in the Software without restriction, including without limitation the rights
> to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
> copies of the Software, and to permit persons to whom the Software is
> furnished to do so, subject to the following conditions:
>
> The above copyright notice and this permission notice shall be included in all
> copies or substantial portions of the Software.
>
> THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
> IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
> FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
> AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
> LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
> OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
> SOFTWARE.

The abdullahsxd README also says: "Licensed under MIT — free to use and adapt."
(https://github.com/abdullahsxd/financial-modelling-templates/blob/main/README.md)

## Considered and not used

- `PacktPublishing/Hands-On-Financial-Modeling-with-Microsoft-Excel-2019` (MIT, "Wazobia Global Ltd" valuation workbook). Not used: it is a companion file to a commercial book, and the workbook has external links to a third party's local OneDrive paths, so it is less clearly the repository owner's own work to license.
- `dbhoga/lbo-model` (MIT, `examples/Atlas_LBO_Base_Case.xlsx`). Not used: the exported workbook contains only values, no formulas, so it exercises almost none of the checks.
- `Hemrock` Standard Financial Model (stated Apache 2.0 on https://www.hemrock.com/license). Not used: the download goes through a pay-what-you-want checkout, so it was not fetched.
- Repositories with no licence file (for example `saisiri-bandaru/three-statement-model`, `louiewee/Excel-BizFin-Templates-Projects`): no licence means no redistribution permission, so they were not used.
