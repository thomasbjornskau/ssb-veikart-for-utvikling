# Kildefiler

Brukes bare hvis du vil bygge `index.html` og `veikart.xlsx` på nytt fra bunnen av.
Til vanlig redigerer du `veikart.xlsx` direkte eller bruker appen.

- `data.py` – startdatasettet (transkribert fra skissen). `python3 data.py .` lager `veikart.xlsx` og `data.json`.
- `index.template.html` – appen uten innebygde data.
- `build.py` – setter `data.json` inn i malen og skriver `index.html`.
