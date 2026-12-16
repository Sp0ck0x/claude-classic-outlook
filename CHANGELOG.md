# Izmaiņu žurnāls

Katrai versijai šeit ir sadaļa `## <versija>`. Tās teksts kļūst par GitHub
versijas aprakstu, un pēc atjaunināšanas Claude to parāda lietotājiem kā
paziņojumu „Kas jauns”. Rakstiet īsi un vienkārši, lietotājiem saprotamā valodā.

## 0.5.1

- **Drošāka atjaunināšana.** Jaunas versijas tiek izlaistas tikai tad, kad uzturētājs tās
  apzināti publicē. Parastas izmaiņas kodā datoros nenonāk.
- Ja izlaistā versija izrādās kļūdaina un tiek atsaukta, datori pie nākamās
  pārbaudes paši atgriežas pie iepriekšējās versijas.

## 0.5.0

- **Automātiska atjaunināšana.** Spraudnis pats pārbauda, vai GitHub ir jauna versija,
  lejupielādē to un, sākot ar nākamo jauno čatu, izmanto to. Vairs nav jāinstalē ar roku.
  Ja atjaunināšana neizdodas, turpina strādāt iepriekšējā versija. To var izslēgt
  spraudņa iestatījumos („Automatic updates”).
- **Paziņojums „Kas jauns”.** Pēc katras atjaunināšanas Claude pirmajā atbildē pastāsta,
  kas mainīts vai pievienots.
- **Spraudņa versija** tagad redzama pogā „Check Outlook connection”.
- Repozitorijs ir publisks, licence ir MIT. Jūsu dati (Excel fails, e-pasti, iestatījumi)
  joprojām glabājas tikai jūsu datorā un OneDrive.

## 0.4.3

- OneDrive koplietotās mapes un SharePoint bibliotēkas (piemēram, citu kolēģu
  koplietotās mapes) tagad tiek atpazītas kā OneDrive, nevis „this PC only”.

## 0.4.2

- Ja pienāk pavadzīme, bet pasūtījums nav atrasts, lapā Orders tiek izveidota
  **dzeltena** rinda ar piezīmi „Jāaizpilda”, lai to varētu aizpildīt ar roku.

## 0.4.1

- Gatava Excel veidne ar izvēlnēm, krāsām un lapu „Instrukcija”.
- Jauni ieraksti vienmēr tiek rakstīti pirmajā tukšajā rindā, arī ja lapa ir iepriekš
  noformēta.

## 0.4.0

- Importa sākuma datums: e-pasti tiek lasīti tikai sākot no izvēlētā datuma.
- Tiek uzskaitīti tikai piegādātāju pasūtījumi.
