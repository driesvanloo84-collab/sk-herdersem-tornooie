# SK Herdersem – Jeugdtornooien

Een online tornooikalender voor de jeugd van SK Herdersem, van U6 tot U19.

## Functies
- Beheerder kan tornooien toevoegen, wijzigen en verwijderen.
- Datum en locatie verplicht, begin- en einduur optioneel, dagdeel voormiddag/namiddag/hele dag.
- Trainer kiest U-ploeg, vult verplicht zijn naam in en aanvaardt of weigert.
- Geselecteerde knop groen bij aanvaarding, rood bij weigering.
- Gedeelde opslag in Netlify Blobs.
- Excel-export met samenvatting en een rij per U-ploeg, ook onbeantwoorde ploegen.

## Publiceren op het bestaande Netlify-project
1. Open je bestaande project **skherdersem** in Netlify. Maak GEEN tweede project aan.
2. Open **Project configuration → Developer settings → Continuous deployment → Repository**, en verbind deze GitHub-repository: `driesvanloo84-collab/sk-herdersem-tornooie`. Kies branch `main`.
3. De configuratie staat in `netlify.toml`: buildcommando `npm run build`, publicatiemap `public`, functionsmap `netlify/functions`.
4. Stel in Netlify bij **Environment variables** deze drie variabelen in, uitsluitend in de Netlify-interface:
   - `ADMIN_EMAIL`: eigen e-mailadres.
   - `ADMIN_PASSWORD`: uniek, sterk wachtwoord.
   - `SESSION_SECRET`: willekeurige sleutel van minimaal 32 tekens. Genereer met `node -e "console.log(require('crypto').randomBytes(32).toString('hex'))"` als Node.js beschikbaar is.
5. Herpubliceer nadat de variabelen zijn ingesteld. Controleer `https://skherdersem.netlify.app/api/groups`: dit moet een JSON-lijst van U6 tot U19 geven.
6. Test een tornooi in twee browsers: voeg in de eerste als beheerder toe, antwoord in de tweede als trainer, controleer daarna status, naam en Excel.

## Belangrijk
- De GitHub-repository bevat geen inloggegevens. Zet nooit wachtwoorden in GitHub-bestanden.
- De trainer heeft **geen persoonlijk account**. Iedereen met de URL kan voor een leeftijdsgroep antwoorden, ook voor een andere ploeg. De ingevoerde naam is dus geen geverifieerde identiteit.
- Alle antwoorden worden opgeslagen in dezelfde centrale opslag op verschillende toestellen.
- De oude demonstratietornooien uit de lokale browseropslag worden niet automatisch overgenomen.
- Deze versie is nog niet live gepubliceerd of end-to-end getest. Controleer de volledige werking vóór gebruik met echte gegevens.
