# Veikart for utvikling i SSB

Interaktivt veikart formet som en solstråle: fem områder (stråler) og tre tidshorisonter (ringer) som går ut fra hjørnet øverst til høyre.

## Filer

| Fil | Hva |
|---|---|
| `index.html` | Hele applikasjonen. Ingen byggesteg. |
| `veikart.xlsx` | Datasettet. Arket **Veikart** har én rad per pin. |

Legg begge filene i roten av repoet og slå på GitHub Pages (Settings → Pages → Deploy from branch).

## Slik flyter endringene

1. Appen leser `veikart.xlsx` fra repoet når siden lastes.
2. Endringer i appen (ny, endre, slett, dra) lagres foreløpig **bare i nettleseren din**.
3. **Last ned Excel** → erstatt `veikart.xlsx` i repoet → alle ser endringene.

Du kan også redigere Excel-filen direkte og laste den opp, eller bruke **Importer Excel** for å se en fil før du publiserer den.

## Kolonner

| Kolonne | Innhold |
|---|---|
| ID | Unik, f.eks. `V-050`. Tom = appen lager en. |
| Område | Formidling · Datafangst · Statistikker på DAPLA · DAPLA · Styring og støtte |
| Tidshorisont | 2026 · 2027 · Etter 2027 |
| Tittel / Beskrivelse | Vises ved pinen. Kort beskrivelse (1–2 linjer) gir best kart. |
| Status | Planlagt (åpen pin) · Pågår (prikk) · Ferdig (fylt) |
| Ansvarlig, Lenke | Vises når man klikker på pinen. |
| X, Y | Plassering i tegneflaten (1845 × 1030). Tom = automatisk plassering. |
| Sist endret | Settes av appen. |

Hvis X/Y ikke ligger i feltet som Område og Tidshorisont peker på, ignoreres de og pinen plasseres automatisk.

## Justere oppsettet

Øverst i skriptet i `index.html` ligger `CONFIG`: navn og farger på områder og horisonter, hvor skillestrålene treffer kanten, ellipsenes størrelse, tittel og undertittel.
