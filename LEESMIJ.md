# ING Groeper — Windows Forms / .NET Framework 4.8

## Openen en starten

1. Pak de hele ZIP uit naar een eigen map.
2. Open INGGroeper.sln in Visual Studio 2022.
3. Installeer zo nodig de workload '.NET desktop development' en het .NET Framework 4.8 targeting pack via Visual Studio Installer.
4. Kies Build > Build Solution en start met F5.

Er zijn geen NuGet-pakketten nodig. Microsoft Excel hoeft niet geïnstalleerd te zijn. De broncode is bedoeld voor Windows; deze levering is in de Linux-werkomgeving niet gecompileerd of met een Windows-interface getest. Er is daarom geen vooraf gebouwde EXE bijgevoegd.

## Gebruik

- Klik op 'ING-bestand openen'. Ondersteund: .xlsx en .csv. Het oude .xls-formaat is niet ondersteund; sla dat eerst op als .xlsx.
- Bij het openen van een ander bestand vervangt de app de huidige lijst. Bestanden worden niet samengevoegd.
- De import zoekt het eerste werkblad met de ING-kolommen. De bijgevoegde voorbeelden bevatten fictieve rekeningnummers en voorbeeldteksten.
- Af wordt intern negatief en Bij positief. Het importbedrag zelf moet positief zijn. CSV-bedragen ondersteunen een decimale komma of punt; Nederlandse duizendtallen zijn mogelijk met een decimale komma (1.234,56).
- Stel de periode in met de vinkjes bij Van en t/m. Groep en zoektekst filteren ook het overzicht en de export. Zoektekst doorzoekt naam, mededelingen en tegenrekening.
- Meerdere posten indelen: kies eerst een groep bij '1. Kies groep'. Vink daarna de gewenste posten aan in de kolom Selecteer en klik op '3. Indelen in gekozen groep'. De posten worden als handmatig ingedeeld gemarkeerd.
- 'Alles aanvinken' selecteert uitsluitend de zichtbare posten; 'Selectie wissen' wist de vinkjes. Na verversen of een filterwijziging worden de vinkjes gewist; de gekozen doelgroep blijft staan.
- Vink 'Alleen nog in te delen' aan om alleen posten met de groep 'Nog indelen' te tonen. Na indelen verdwijnen die posten uit deze gefilterde lijst. Zet de groepsfilter op 'Alle groepen' om alle nog in te delen posten binnen de gekozen periode en zoektekst te zien. Het filter geldt ook voor totalen en export.
- Kies direct in de kolom Groep een andere groep. Dit markeert de transactie als handmatig ingedeeld.
- 'Opnieuw indelen' past de regels opnieuw toe en behoudt handmatige indelingen zolang hun groep bestaat.
- 'Regel uit selectie' opent een nieuwe regel op basis van de naam van de geselecteerde transactie. Pas de zoektekst, richting en groep aan en sla op.
- 'Groepen en regels' toont links één groep per regel. Vul rechts een bestaande groepsnaam exact in. Verwijder een regel met de knop of via de rijselector en Delete.
- Elke regel bevat één zoektekst. Gebruik meerdere regels voor verschillende winkels in dezelfde groep.
- Laagste prioriteitsgetal wint. Bij gelijke prioriteit wint de eerste passende regel in de lijst. Herkenning is hoofdletterongevoelig en zoekt of de tekst voorkomt. Alle = ontvangsten en uitgaven, Af = uitsluitend uitgaven, Bij = uitsluitend ontvangsten.
- Groep verwijderen: verwijder of wijzig eerst de bijbehorende regels. Transacties uit een verwijderde groep worden opnieuw ingedeeld.
- 'Exporteer selectieperiode' schrijft alle zichtbare transacties naar een UTF-8 CSV-bestand dat Excel kan openen, inclusief de groepen en de aanduiding Handmatig. Export is een rapport, geen bestand om weer als ING-afschrift te importeren.

## Opslag en privacy

Groepen en regels worden lokaal opgeslagen in:

%LocalAppData%\INGGroeper\groepen.json

De vorige versie staat na een wijziging in groepen.json.bak. Het voorbeeld groepen-voorbeeld.json is alleen ter illustratie; de app gebruikt bovenstaande lokale locatie. Bij een ongeldig bestaand JSON-bestand sluit de app om onbedoeld overschrijven te voorkomen. Herstel dan handmatig de JSON of de back-up.

Transacties en handmatige indelingen staan alleen in het geheugen. Exporteer voordat je afsluit of een ander bestand opent. Het oorspronkelijke ING-bestand wordt niet gewijzigd. De app verstuurt geen gegevens en maakt geen verbinding met ING. Exportbestanden bevatten rekeninggegevens; bewaar ze op een passende plek.

De totalen zijn kasstromen per groep: overboekingen naar een spaarrekening tellen ook mee als uitgaande kasstroom. Het zijn geen automatische fiscale of boekhoudkundige kosten. Filter op Sparen om deze overboekingen apart te bekijken. 'Saldo' in het overzicht is ontvangsten minus uitgaven, geen berekend banksaldo. Het banksaldo uit het bestand staat in de transactiekolom Saldo.

## Voorbeeld

Open voorbeelden/ING-voorbeeld.xlsx of voorbeelden/ING-voorbeeld.csv.

Verwachte indeling met de standaardregels:

| Naam | Groep | Bedrag met teken |
| --- | --- | ---: |
| Oranje Spaarrekening | Sparen | -2500,00 |
| Voorbeeld Studio | Salaris | 1500,00 |
| BELASTINGDIENST | Belastingen | -73,00 |
| Alipay EUROPE LTD S.A | Webwinkels | -10,44 |
| Voorbeeld ontvanger | Nog indelen | -43,00 |

Ontvangsten: 1500,00. Uitgaven: 2626,44. Saldo kasstromen: -1126,44.

## Bestandsbeperkingen

De import accepteert de opgegeven ING-koppen, Nederlandse datums (dd-MM-yyyy), yyyyMMdd en standaard Excel-datumcellen. Geen versleutelde Excelbestanden, macro's of bestanden met het Excel-1904-datumsysteem. Bij een ongeldige transactierij stopt de hele import met een melding; de eerder geopende lijst blijft behouden. CSV ondersteunt puntkomma, komma en tab, aanhalingstekens, velden met regeleinden, UTF-8 en Windows-1252.
