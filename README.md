# Planleggingstidslinje

En interaktiv tidslinje for rådgiver og klient. Den har ingen server og ingen database: alt lagres i nettleseren (localStorage).

## Kom i gang i Cursor – steg for steg

1. **Pakk ut** mappen `tidslinje-cursor` der du vil ha den.
2. **Åpne mappen i Cursor:** File → Open Folder… → velg `tidslinje-cursor`.
3. **Åpne terminalen i Cursor:** View → Terminal (eller Ctrl+` / Cmd+`).
4. **Start en lokal server.** Velg ett av alternativene:
   - Med Node.js: `npm start` (siden åpnes på http://localhost:5173)
   - Med Python: `python3 -m http.server 5173`
   - Med utvidelsen *Live Server*: høyreklikk på `index.html` → "Open with Live Server".
5. **Åpne** http://localhost:5173 i nettleseren.

> Siden må åpnes via `http://`, ikke ved å dobbeltklikke på `index.html` (`file://`).
> Ellers fungerer ikke logoen i PowerPoint-eksporten.

Nettleseren trenger internett første gang. React, PptxGenJS, skrifttypen Hanken Grotesk og Boxicons-ikonene hentes fra nettet (unpkg.com og Google Fonts).

## Filene

| Fil | Hva den gjør |
|---|---|
| `index.html` | Startsiden. Laster stiler, biblioteker og appen i riktig rekkefølge. |
| `app.js` | **All logikk:** perioder, hendelsesbibliotek, dra og slipp, redigering, lagring, eksport (PDF, PowerPoint, .ics, JSON). Klassen `Component` og metoden `renderVals()`. |
| `template.js` | **Malen (HTML-en)** for hele siden, lagret som tekst i `window.DC_TEMPLATE`. |
| `app.css` | Egne stiler (utskrift, hover på søppelbøtta osv.). |
| `dc-runtime.js` | En liten motor som gjør malen om til React. |
| `ds/spwm/` | Designsystemet: farger (`tokens.css`), komponenter (`components/bundle.js`), logoer. |

## Slik henger det sammen

1. `app.js` regner ut alle verdier i `renderVals()`, for eksempel `periodLabel`, `cards` og funksjoner som `onDrop`.
2. `template.js` bruker verdiene i malen:
   - `{{navn}}` setter inn en verdi.
   - `<sc-if value="{{x}}">…</sc-if>` vises bare når `x` er sann.
   - `<sc-for list="{{liste}}" as="e">…</sc-for>` gjentas for hvert element.
   - `<x-import component-from-global-scope="…Button">` bruker en knapp, et merke eller et ikon fra designsystemet.
3. `dc-runtime.js` leser malen og tegner den med React. Når `setState` kalles, tegnes siden på nytt.

## Vanlige endringer

- **Nye hendelsestyper:** søk etter `Gradvis implementering` i `app.js` og legg til en linje i samme liste.
  - Ikonnavn er Boxicons-navn, se boxicons.com.
- **Tekster og knapper:** endre dem i `template.js`. Malen er én lang tekststreng.
  - Det kan være enklere å ha malen som egen `.html`-fil og hente den med `fetch`.
- **Farger og skrift:** `ds/spwm/tokens.css`.

## Lagring

- **Planen:** lagres automatisk i nettleseren under nøkkelen `sp-planleggingstidslinje-v1`.
- **Visningsvalg:** høyde, nøkkeltall og verktøylinje lagres hver for seg.
- **Flytte en plan til en annen maskin:** bruk Eksporter → «Eksporter plan (JSON)», og deretter «Importer plan» på den andre maskinen.
