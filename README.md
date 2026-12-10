# Excel Sorteren

Webapplicatie (Flask-backend met React-frontend) om `.xlsx`-bestanden volgens een vaste systeem-prompt te herorganiseren. Alleen de kolomnamen en het ingestelde aantal eerste gegevensrijen worden naar de gekozen provider gestuurd; het volledige bestand wordt niet geüpload. Ook Ollama op de eigen computer wordt ondersteund.

## Instellen

1. Installeer Python 3.11 of nieuwer.
2. Maak in deze map een `.env` aan op basis van `.env.example`.
3. Vul de API-key, basis-URL en model- of deploymentnaam van je provider in. De app ondersteunt OpenAI, Azure OpenAI, Mistral en Ollama; je kunt de waarden ook in de webinterface aanpassen.
4. Open PowerShell in deze map en voer uit:

   ```powershell
   py -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   .\.venv\Scripts\python.exe web_app.py
   ```

De API-key kan ook rechtstreeks in de webinterface worden ingevuld en wordt niet opgeslagen. `.env` hoort naast `web_app.py` te staan.

## Webinterface (browser en Figma)

Open na het opstarten van de webserver `http://127.0.0.1:8000`. Upload een `.xlsx`-bestand, kies een provider en start de verwerking. De verwerkte `.xlsx`, de preview, de datatransformatiefunctie en een AI-gegenereerde `.bas`-module voor **VoegNieuwBedrijfToe** en **RegistreerContactmoment** verschijnen in de browser. De AI krijgt voor het genereren van de VBA alleen de vaste werkbladschema's; de VBA wordt nooit op de server uitgevoerd. De interface toont de module en importstappen en biedt beide bestanden apart aan. Controleer VBA-code altijd zelf voordat je deze importeert of inschakelt.

### Prompt-modus (Stap 4)

Op Stap 4 kies je hoe AI-instructies worden gebruikt:

- **Standaard prompt + aanvullingen (Aanbevolen)**: de ingebouwde CRM-structuur (6 tabbladen, keuzelijsten en opmaak) blijft leidend; het optionele tekstveld wordt als aanvullende instructie meegestuurd.
- **Volledig eigen prompt**: de standaard CRM-mapping wordt niet afgedwongen. Het tekstveld is dan verplicht (max. 6000 tekens) en bepaalt volledig welke tabbladen en kolommen in het resultaatbestand komen. In deze modus worden de tabbladen dynamisch uit de AI-output opgebouwd en is er geen vaste CRM-`.bas`-macro (er verschijnt een melding in plaats van macro's).

De modus wordt als `prompt_mode` (`recommended` of `custom_only`) meegestuurd in de FormData van `POST /api/process`.

### Losgekoppelde frontend en cloud-deployment

De Flask-backend biedt `GET /api/providers`, `POST /api/test-key` en `POST /api/process`. De providerlijst retourneert alleen de ingestelde URL en modelnaam, nooit sleutels uit `.env`. Een losse frontend stuurt de API-key van de gebruiker in de JSON-body van `/api/test-key` en als `api_key`-form-field van `/api/process`; de backend bewaart deze niet. Verwerkte downloads blijven tijdelijk in het geheugen beschikbaar.

Installeer voor alleen de webserver `requirements.txt` en start lokaal met `python web_app.py`, of bouw de meegeleverde Docker-image met `docker build -t excel-sorteren .`. Stel `CORS_ALLOW_ORIGINS` in op een komma-gescheiden lijst van exacte frontend-origins; de standaard `*` staat alle origins toe. `CLOUD_MODE=true` verbergt en weigert de lokale Ollama-provider. Voor publieke deployment: gebruik HTTPS en toegangsbeveiliging via een vertrouwde reverse proxy. Stel `PROXY_FIX_HOPS` in op het aantal vertrouwde proxies dat `X-Forwarded-*`-headers toevoegt; gebruik `0` als die headers niet van een vertrouwde proxy komen. Gunicorn draait met één worker omdat tijdelijke downloadbestanden in procesgeheugen worden bewaard.

### VBA-module handmatig toevoegen

1. Download zowel het verwerkte `.xlsx`-bestand als het `.bas`-bestand.
2. Open de `.xlsx` in Excel voor Windows of Mac en controleer de werkbladen en invoerformulieren.
3. Bekijk alle VBA-broncode in de webapp en test bij voorkeur op een kopie. Importeer alleen code die je vertrouwt; de automatische controle is geen volledige veiligheidsanalyse.
4. Maak zo nodig het tabblad **Ontwikkelaars** zichtbaar via de Excel-instellingen voor het lint.
5. Open de VBA-editor met **Alt+F11** (Windows) of **Option+F11** (Mac).
6. Kies in de VBA-editor **Bestand > Bestand importeren** en selecteer het `.bas`-bestand.
7. Sluit de editor en sla de werkmap op als **Excel-werkmap met macro's (*.xlsm)**.
8. Sluit en open het `.xlsm`-bestand opnieuw. Schakel macro's alleen in nadat je de code hebt gecontroleerd.
9. Voer **VoegNieuwBedrijfToe** of **RegistreerContactmoment** handmatig uit via **Ontwikkelaars > Macro's**. Je kunt desgewenst zelf een knop toevoegen en aan de betreffende macro koppelen.

Voor lokaal gebruik kan de pagina rechtstreeks in een browser geopend worden. Als je de server op een andere machine of via internet beschikbaar maakt, gebruik dan HTTPS en authenticatie via een vertrouwde reverse proxy en beperk toegang tot vertrouwde gebruikers. De webserver bindt standaard alleen aan `127.0.0.1`; verander `WEB_HOST` alleen wanneer je bewust netwerktoegang wilt toestaan. De providerverbinding wordt vanaf de webserver gemaakt: een Ollama-URL op `localhost` verwijst dus naar de servermachine, niet naar de computer van de browsergebruiker.

### Figma-plugin installeren en thema's aanpassen

De pluginbestanden staan in [`figma-plugin`](./figma-plugin). De plugin biedt de bestaande upload-, AI-verwerkings- en downloadfunctionaliteit in een Figma-paneel. De interface heeft drie voorbeeldstijlen en kan lokale Figma-variabelen gebruiken als design-tokens.

1. Start eerst de backend met `.\.venv\Scripts\python.exe web_app.py`.
2. Open Figma Desktop en kies **Plugins > Development > New plugin**. Maak een Figma Design-plugin met een eigen UI om een plugin-ID te laten aanmaken.
3. Kopieer dat ID naar het veld `id` in `figma-plugin\manifest.json`.
4. Kies **Plugins > Development > Import plugin from manifest...** en selecteer `figma-plugin\manifest.json`.
5. Start **Excel Sorteren** via **Plugins > Development**. Laat de verwerkingsserver in het pluginpaneel op `http://localhost:8000` staan.
6. Kies **Maak voorbeeldtokens** om in het huidige Figma-bestand de collectie **Excel Sorteren UI** met modes **Studio**, **Warm** en **Night** te maken.
7. Pas de variabelen in Figma aan, kies **Laad Figma-variabelen** in de plugin en pas een collectie/mode toe. De wijzigingen stylen het pluginpaneel; ze veranderen niet automatisch de losse browserapp.

De plugin UI is een HTML-paneel, geen set versleepbare Figma-frames. Figma-variabelen maken de kleuren, typografie en hoeken aanpasbaar vanuit het Figma-bestand. De ontwikkelmanifest staat alleen `http://localhost:8000` toe; voor een gedeelde backend vervang je `"none"` in `networkAccess.allowedDomains` door de exacte HTTPS-host en importeer/publiceer je de plugin opnieuw. Figma documenteert de [pluginmanifest- en netwerktoegang](https://developers.figma.com/docs/plugins/manifest/), de [plugin-UI](https://developers.figma.com/docs/plugins/creating-ui/) en [variabelen via de Plugin API](https://developers.figma.com/docs/plugins/working-with-variables/).

De VBA-module is apart van het `.xlsx`-bestand en moet handmatig worden geïmporteerd en als `.xlsm` worden opgeslagen. VBA werkt alleen in Excel-desktop, niet in Figma of Excel voor het web. De server voert de gegenereerde macro's niet uit.

### Ollama

Installeer Ollama en download eerst een model, bijvoorbeeld met `ollama pull llama3.2`. Kies daarna **Ollama (lokaal)** in de app en gebruik de standaard-URL `http://localhost:11434/v1` met de modelnaam die je hebt gedownload. Een API-key is voor de lokale Ollama-server niet nodig. De app accepteert onversleutelde HTTP alleen voor een Ollama-server op localhost; een extern endpoint moet HTTPS gebruiken.

Het veld **Voorbeeldrijen als context** bepaalt hoeveel beginrijen naar het model worden gestuurd. Stel een waarde tussen 0 en 1000 in (standaard 3); 0 stuurt alleen de kolomnamen. Het daadwerkelijke aantal rijen wordt bovendien beperkt tot het aantal rijen in het bestand.

Bij veel kolommen worden de kolomnamen één keer meegestuurd en bevatten de contextregels alleen niet-lege cellen. AI-code wordt gestreamd; tijdens het genereren toont de statusbalk het aantal ontvangen tekens. De aanvraag-timeout is 10 minuten. De AI krijgt één generatiepoging met `max_tokens=4096`; Ollama gebruikt daarnaast `num_ctx=16384`. De stream wordt afgebroken als dezelfde 300 tekens vier keer achter elkaar worden herhaald.

## Privacy en code-uitvoering

De app verstuurt nooit het volledige werkblad. Voor iedere verwerking vraagt de app toestemming om de kolomnamen en het ingestelde aantal voorbeeldrijen naar de gekozen provider/server te sturen. Cloud-API's vereisen HTTPS; HTTP is alleen toegestaan voor Ollama op localhost. Met de standaard Ollama-configuratie blijft de verwerking van context op je eigen computer. Zero Data Retention, EU-verwerking en het niet gebruiken van data voor modeltraining zijn bij externe providers afhankelijk van de provider, het account/deployment en de toepasselijke overeenkomst; controleer die instellingen zelf.

De AI genereert alleen een compacte `extract_tables(df)`-functie die lokaal in een beperkte omgeving de zes DataFrames voorbereidt. De app bouwt daarna zelf deterministisch de 14 Excel 2.0-tabbladen (inclusief het controletabblad **Foutcontrole** met een fout/waarschuwing-overzicht en oplosadvies per rij), tabellen, formulieren, formules, keuzelijsten, validaties en opmaak; AI-code kan geen werkbladen wijzigen of bestanden opslaan. De verwerking gebruikt altijd de vaste systeem-prompt; de gebruiker hoeft geen aanvullende verwerkingsinstructie op te geven. De tabbladen **Voeg een nieuw bedrijf toe** en **Registreer contactmoment** bevatten knoppen om invoer automatisch aan de opslagtabel toe te voegen. Onveilige imports, bestands-/netwerkacties en niet-toegestane Python-constructies worden geweigerd. Bij ongeldige AI-code zijn maximaal drie generatiepogingen beschikbaar; na iedere fout krijgt de AI gerichte feedback. Als de code daarna nog ongeldig is of is afgekapt, wordt dat expliciet gemeld. Dit is geen vervanging voor het controleren van de getoonde functie of voor een OS-level sandbox.
