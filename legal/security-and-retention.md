---
title: Security & Data Retention Policy
label: Security
summary: Controls, logs and backups
version: 1.0
status: published
updated: 2026-12-22
order: 3
---

## 1. Doel en reikwijdte

Dit beleid beschrijft de uitgangspunten en maatregelen voor de beveiliging van de infrastructuur van **C14h19no2 Infrastructure**, evenals de wijze waarop gegevens en back-ups worden bewaard en verwijderd.

Het beleid is van toepassing op de diensten en systemen die onder C14h19no2 Infrastructure worden beheerd. Het is bedoeld als algemene beschrijving van de toegepaste beveiligings- en beheermaatregelen. Om veiligheidsredenen worden geen volledige technische configuraties, interne netwerkdetails of andere operationeel gevoelige gegevens gepubliceerd.

## 2. Beheer en toegangsbeveiliging

De infrastructuur wordt centraal beheerd. Volledige beheerdersrechten zijn beperkt tot één aangewezen beheerder. Beheerfuncties en backend-omgevingen zijn uitsluitend toegankelijk via een beheerdersaccount.

Gebruikers krijgen uitsluitend toegang tot hun eigen account en de diensten waarvoor zij toestemming hebben gekregen. Zij hebben geen toegang tot gegevens of accounts van andere gebruikers, tenzij een functionaliteit hen uitdrukkelijk toestaat bepaalde inhoud met andere gebruikers te delen.

Toegang wordt waar mogelijk beschermd met aanvullende authenticatiemaatregelen, waaronder multi-factor-authenticatie. Toegang en beveiligingsgebeurtenissen kunnen worden geregistreerd om misbruik te signaleren en de veiligheid van de infrastructuur te ondersteunen.

## 3. Beveiliging van gegevens en opslag

Er worden passende technische en organisatorische maatregelen toegepast om opgeslagen gegevens te beschermen tegen ongeautoriseerde toegang, verlies, wijziging of openbaarmaking.

De primaire opslagomgeving, waarin onder meer belangrijke interne applicatiegegevens worden bewaard, maakt gebruik van versleuteling van opgeslagen gegevens (*encryption at rest*).

Een afzonderlijke opslagomgeving wordt momenteel nog niet volledig versleuteld opgeslagen. Voor deze omgeving zijn aanvullende fysieke en toegangsbeperkende beveiligingsmaatregelen getroffen. Verdere verbetering van de versleuteling van deze opslagomgeving is voorzien. Totdat deze verbetering is uitgevoerd, wordt niet gegarandeerd dat alle opgeslagen gegevens op iedere opslaglocatie versleuteld zijn.

Opslagapparatuur bevindt zich in een fysiek beveiligde omgeving met beperkte toegang en aanvullende beveiligings- en detectiemaatregelen. Waar noodzakelijk kunnen automatische beschermingsmaatregelen worden geactiveerd om apparatuur en gegevens te beschermen.

### 3.1 End-to-end-encryptie

Waar dit door de betreffende dienst wordt ondersteund en passend is voor de verwerking, wordt gebruikgemaakt van end-to-end-encryptie (E2EE). Hierbij worden gegevens versleuteld voordat ze worden verzonden en kunnen deze uitsluitend door daarvoor geautoriseerde eindpunten worden ontsleuteld. Dit helpt voorkomen dat tussenliggende systemen of onbevoegde partijen toegang krijgen tot de inhoud van communicatie en gegevens.

Voor de toepassing van end-to-end-encryptie worden de daarvoor aanbevolen cryptografische standaarden en beveiligingspraktijken gevolgd, voor zover deze door de betreffende dienst worden ondersteund.

Niet iedere dienst of ieder type gegevens maakt gebruik van end-to-end-encryptie. Ook kunnen bepaalde gegevens, zoals technische metadata, accountgegevens of gegevens die nodig zijn voor het functioneren van een dienst, buiten deze versleuteling vallen.

Gebruikers kunnen per dienst controleren of end-to-end-encryptie wordt toegepast en welke gegevens daaronder vallen. Deze informatie is waar mogelijk terug te vinden in de betreffende dienst of de bijbehorende documentatie. Voor aanvullende vragen over de toepassing van encryptie kan contact worden opgenomen via **contact@c14h19no2.nl**.

## 4. Beveiliging van netwerkverbindingen

Communicatie met de infrastructuur verloopt via versleutelde verbindingen. Onversleutelde toegang tot de aangeboden diensten wordt niet ondersteund.

Voor beveiligde verbindingen worden actuele TLS-configuraties en passende cryptografische standaarden toegepast. Waar ondersteund, wordt gebruikgemaakt van moderne hybride sleuteluitwisseling. TLS-certificaten worden automatisch vernieuwd om de continuïteit en betrouwbaarheid van beveiligde verbindingen te ondersteunen.

## 5. Monitoring, kwetsbaarheden en updates

De infrastructuur en de daarop draaiende diensten worden periodiek gecontroleerd op beschikbare updates, verouderde softwareversies en bekende beveiligingskwetsbaarheden, waaronder kwetsbaarheden die als CVE zijn gepubliceerd.

Geautomatiseerde controles, waaronder AI-ondersteunde monitoring, vergelijken geïnstalleerde versies met beschikbare beveiligingsinformatie. Bevindingen worden dagelijks aan de beheerder gerapporteerd.

Updates worden regelmatig beoordeeld en geïnstalleerd. Kritieke beveiligingsupdates krijgen voorrang. Het streven is om kritieke beveiligingsproblemen binnen 24 uur na identificatie te verhelpen. Wanneer directe oplossing niet mogelijk is, worden waar passend tijdelijke beschermingsmaatregelen getroffen. Kwetsbare of verouderde onderdelen worden bijgewerkt, vervangen of verwijderd wanneer dat noodzakelijk is.

## 6. Logging en bewaartermijnen

Loggegevens worden gebruikt voor beveiliging, foutopsporing, beheer en het onderzoeken van mogelijke incidenten. De volgende standaardbewaartermijnen worden gehanteerd:

| Gegevenscategorie | Bewaartermijn |
| --- | --- |
| Authenticatie- en aanmeldingslogs | 90 dagen |
| Reverse-proxy- en verbindingslogs | 7 dagen |
| Back-ups | Maximaal 7 dagen |

Wanneer gegevens langer moeten worden bewaard om een concreet beveiligingsincident te onderzoeken of om aan een wettelijke verplichting te voldoen, kan de bewaartermijn voor de betreffende gegevens worden verlengd voor zover dat noodzakelijk is. Daarna worden de gegevens verwijderd of niet langer bewaard.

## 7. Back-ups en herstel

Er worden geautomatiseerde back-ups gemaakt, in beginsel eenmaal per 24 uur. Wanneer dat voor onderhoud of beheer noodzakelijk is, kunnen aanvullende back-ups worden gemaakt.

Back-ups worden versleuteld opgeslagen. Voor de versleuteling wordt een willekeurig gegenereerde sleutel gebruikt die aan het beheerdersaccount is gekoppeld. De technische details van sleutelbeheer worden om veiligheidsredenen niet openbaar gemaakt.

Back-ups worden maximaal zeven dagen bewaard. Herstelprocedures worden periodiek getest om te controleren of gegevens daadwerkelijk vanuit back-ups kunnen worden teruggezet. Back-ups zijn bedoeld om gegevensverlies en langdurige onderbreking van diensten te beperken; zij vormen geen garantie dat ieder gegevensverlies onder alle omstandigheden kan worden voorkomen.

## 8. Verwijdering van gegevens

Wanneer een account wordt verwijderd of de toegang tot een dienst wordt beëindigd, worden de bijbehorende gegevens verwijderd voor zover dit binnen de betreffende dienst en de beheerprocedures mogelijk is en er geen wettelijke of zwaarwegende beveiligingsreden bestaat om bepaalde gegevens tijdelijk te bewaren.

Gegevens die in back-ups zijn opgenomen, kunnen nog aanwezig zijn totdat de betreffende back-up volgens de reguliere bewaartermijn wordt overschreven of verwijderd. Back-ups worden maximaal zeven dagen bewaard. Gegevens die na herstel opnieuw beschikbaar zouden komen, worden waar nodig opnieuw verwijderd.

## 9. Beveiligingsincidenten

Een beveiligingsincident wordt onderzocht en waar nodig worden maatregelen getroffen om verdere ongeautoriseerde toegang, openbaarmaking, wijziging of verlies van gegevens te voorkomen. Dit kan onder meer bestaan uit het beperken of tijdelijk uitschakelen van toegang tot getroffen systemen of diensten.

Wanneer persoonsgegevens van gebruikers mogelijk zijn betrokken bij een incident en er een relevant risico bestaat dat hun gegevens zijn blootgesteld of gecompromitteerd, worden de betrokken gebruikers per e-mail geïnformeerd. Daarbij wordt, voor zover op dat moment bekend, toegelicht wat mogelijk is getroffen en welke maatregelen zijn of worden genomen.

Wanneer een wettelijke meld- of informatieplicht van toepassing is, worden de daarvoor geldende wettelijke vereisten en termijnen gevolgd. Niet ieder technisch incident leidt automatisch tot een melding aan gebruikers; dit is afhankelijk van de aard en mogelijke gevolgen van het incident.

## 10. Onderhoud en doorlopende verbetering

De beveiliging van de infrastructuur wordt periodiek beoordeeld. Beveiligingsmaatregelen, softwareversies en beheerprocedures kunnen worden aangepast wanneer nieuwe risico's, kwetsbaarheden of technische ontwikkelingen daartoe aanleiding geven.

C14h19no2 Infrastructure streeft naar een passende en voortdurende verbetering van de beveiliging. Geen enkele technische of organisatorische maatregel kan echter garanderen dat systemen onder alle omstandigheden volledig vrij blijven van beveiligingsrisico's.

## 11. Wijzigingen en versiebeheer

Dit beleid kan worden bijgewerkt wanneer de infrastructuur, beveiligingsmaatregelen, bewaartermijnen of relevante wettelijke vereisten veranderen. De actuele versie wordt gepubliceerd via de juridische documentatiepagina van C14h19no2 Infrastructure.

De vermelde maatregelen beschrijven de inrichting en werkwijze zoals die op de ingangsdatum van de betreffende versie gelden. Toekomstige wijzigingen worden verwerkt in een bijgewerkte versie van dit beleid.
