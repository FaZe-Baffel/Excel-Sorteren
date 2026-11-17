# Excel Sorteren

Native Windows-app in Python/CustomTkinter om `.xlsx`-bestanden met een AI-instructie te herorganiseren. Het volledige bestand wordt lokaal verwerkt; alleen de kolomnamen en het ingestelde aantal eerste gegevensrijen worden naar de gekozen provider gestuurd. Ook Ollama op de eigen computer wordt ondersteund.

## Instellen

1. Installeer Python 3.11 of nieuwer.
2. Maak in deze map een `.env` aan op basis van `.env.example`.
3. Vul de API-key, basis-URL en model- of deploymentnaam van je provider in. De app ondersteunt OpenAI, Azure OpenAI, Mistral en Ollama; je kunt de waarden ook in de app aanpassen.
4. Open PowerShell in deze map en voer uit:

   ```powershell
   py -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   .\.venv\Scripts\python.exe main.py
   ```

De API-key kan ook rechtstreeks in de app worden ingevuld en wordt niet opgeslagen. `.env` hoort naast `main.py` te staan, of naast `main.exe` wanneer de app is gebouwd.

### Ollama

Installeer Ollama en download eerst een model, bijvoorbeeld met `ollama pull llama3.2`. Kies daarna **Ollama (lokaal)** in de app en gebruik de standaard-URL `http://localhost:11434/v1` met de modelnaam die je hebt gedownload. Een API-key is voor de lokale Ollama-server niet nodig. De app accepteert onversleutelde HTTP alleen voor een Ollama-server op localhost; een extern endpoint moet HTTPS gebruiken.

Het veld **Voorbeeldrijen als context** bepaalt hoeveel beginrijen naar het model worden gestuurd. Stel een waarde tussen 0 en 1000 in (standaard 3); 0 stuurt alleen de kolomnamen. Het daadwerkelijke aantal rijen wordt bovendien beperkt tot het aantal rijen in het bestand.

Bij veel kolommen worden de kolomnamen één keer meegestuurd en bevatten de contextregels alleen niet-lege cellen. AI-code wordt gestreamd; tijdens het genereren toont de statusbalk het aantal ontvangen tekens. De aanvraag-timeout is 10 minuten. Ollama gebruikt `num_ctx=16384` en `max_tokens=16384`; voor cloud-providers laat de app de provider de maximale outputlengte bepalen.

## Windows-executable bouwen

Voer `build.bat` uit vanuit Verkenner of PowerShell. De standalone executable verschijnt als `dist\main.exe`. Kopieer desgewenst ook je `.env` naast de `.exe`; deel die nooit.

## Privacy en code-uitvoering

De app verstuurt nooit het volledige werkblad. Voor iedere verwerking vraagt de app toestemming om de kolomnamen en het ingestelde aantal voorbeeldrijen naar de gekozen provider/server te sturen. Cloud-API's vereisen HTTPS; HTTP is alleen toegestaan voor Ollama op localhost. Met de standaard Ollama-configuratie blijft de verwerking van context op je eigen computer. Zero Data Retention, EU-verwerking en het niet gebruiken van data voor modeltraining zijn bij externe providers afhankelijk van de provider, het account/deployment en de toepasselijke overeenkomst; controleer die instellingen zelf.

AI-code wordt lokaal uitgevoerd om een leeg openpyxl-werkboek op te bouwen vanuit het DataFrame, met een beperkte set pandas- en openpyxl-bewerkingen. De code kan tabbladen, Excel-tabellen, formules, gegevensvalidatie en opmaak toevoegen. Imports, bestands-/netwerktoegang, workbook-opslag vanuit modelcode en andere niet-toegestane Python-constructies worden geweigerd. Bij een syntaxfout vraagt de app het model eenmaal om correctie; afgekapt output wordt expliciet gemeld. Dit is geen vervanging voor het controleren van de getoonde code of voor een OS-level sandbox.
