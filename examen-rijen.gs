/**
 * Voegt de mondelinge examens toe aan het tabblad "Planning".
 * Eenmalig uitvoeren: kies de functie "voegExamenToe" en klik op Uitvoeren.
 * Rijen en vinkjes van de feedbackgesprekken blijven staan. Is een student verplaatst,
 * voer de functie dan opnieuw uit: de oude examenrij verdwijnt en de nieuwe komt erbij.
 */
function voegExamenToe() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Planning');
  const nu = new Set(EXAMENS.map(r => r[0]));
  const v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i > 0; i--) {
    const k = String(v[i][0]);
    if (/^2027-01-1[45]_/.test(k) && !nu.has(k)) sh.deleteRow(i + 1);
  }
  const er = new Set(sh.getDataRange().getValues().map(r => String(r[0])));
  const rows = EXAMENS.filter(r => !er.has(r[0])).map(r => [...r, false, '']);
  if (!rows.length) return;
  const start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, 2).setNumberFormat('@');
  sh.getRange(start, 1, rows.length, 8).setValues(rows);
  sh.getRange(start, 7, rows.length, 1).insertCheckboxes();
  sh.getRange(start, 8, rows.length, 1).setNumberFormat('dd/mm hh:mm');
}

// sleutel, datum, dagdeel, uur, docent, student
const EXAMENS = [
  ["2027-01-14_De-Laender-Timo", "2027-01-14", "vm", "08:30-08:50", "Stijn en Joris", "De Laender Timo"],
  ["2027-01-14_Heyman-Angelo", "2027-01-14", "vm", "08:50-09:10", "Stijn en Joris", "Heyman Angelo"],
  ["2027-01-14_De-Cock-Thibo", "2027-01-14", "vm", "09:10-09:30", "Stijn en Joris", "De Cock Thibo"],
  ["2027-01-14_Maesschalck-Ilana", "2027-01-14", "vm", "09:30-09:50", "Stijn en Joris", "Maesschalck Ilana"],
  ["2027-01-14_Ojuri-Tobi", "2027-01-14", "vm", "09:50-10:10", "Stijn en Joris", "Ojuri Tobi"],
  ["2027-01-14_Barbe-Zino", "2027-01-14", "vm", "10:25-10:45", "Stijn en Joris", "Barbé Zino"],
  ["2027-01-14_De-Smet-Max", "2027-01-14", "vm", "10:45-11:05", "Stijn en Joris", "De Smet Max"],
  ["2027-01-14_De-Staelen-Bo", "2027-01-14", "vm", "11:05-11:25", "Stijn en Joris", "De Staelen Bo"],
  ["2027-01-14_Segers-Yana", "2027-01-14", "vm", "11:25-11:45", "Stijn en Joris", "Segers Yana"],
  ["2027-01-14_Vasseur-Riet", "2027-01-14", "vm", "11:45-12:05", "Stijn en Joris", "Vasseur Riet"],
  ["2027-01-14_Ostyn-Ameline", "2027-01-14", "nm", "13:00-13:20", "Stijn en Joris", "Ostyn Améline"],
  ["2027-01-14_Dobbelaere-Maaike", "2027-01-14", "nm", "13:20-13:40", "Stijn en Joris", "Dobbelaere Maaike"],
  ["2027-01-14_Van-Beveren-Axelle", "2027-01-14", "nm", "13:40-14:00", "Stijn en Joris", "Van Beveren Axelle"],
  ["2027-01-14_Baes-Marie", "2027-01-14", "nm", "14:00-14:20", "Stijn en Joris", "Baes Marie"],
  ["2027-01-14_De-Ruyver-Eline", "2027-01-14", "nm", "14:20-14:40", "Stijn en Joris", "De Ruyver Eline"],
  ["2027-01-14_Christiaens-Milan", "2027-01-14", "nm", "14:55-15:15", "Stijn en Joris", "Christiaens Milan"],
  ["2027-01-14_Beernaert-Leonardo", "2027-01-14", "nm", "15:15-15:35", "Stijn en Joris", "Beernaert Leonardo"],
  ["2027-01-14_Deliveyne-Ellen", "2027-01-14", "nm", "15:35-15:55", "Stijn en Joris", "Deliveyne Ellen"],
  ["2027-01-14_Afia-Boutaina", "2027-01-14", "nm", "15:55-16:15", "Stijn en Joris", "Afia Boutaina"],
  ["2027-01-14_Pauwels-Senne", "2027-01-14", "nm", "16:15-16:35", "Stijn en Joris", "Pauwels Senne"],
  ["2027-01-15_Slingeneyer-Leeloo", "2027-01-15", "vm", "08:30-08:50", "Stijn en Joris", "Slingeneyer Leeloo"],
  ["2027-01-15_Temmerman-Jordi", "2027-01-15", "vm", "08:50-09:10", "Stijn en Joris", "Temmerman Jordi"],
  ["2027-01-15_Pareit-Melana", "2027-01-15", "vm", "09:10-09:30", "Stijn en Joris", "Pareit Melana"],
  ["2027-01-15_Nevejans-Amber", "2027-01-15", "vm", "09:30-09:50", "Stijn en Joris", "Nevejans Amber"],
  ["2027-01-15_Mommerency-Esmee", "2027-01-15", "vm", "09:50-10:10", "Stijn en Joris", "Mommerency Esmée"],
  ["2027-01-15_Lerooij-Stan", "2027-01-15", "vm", "10:25-10:45", "Stijn en Joris", "Lerooij Stan"],
  ["2027-01-15_Verbeke-Thibo", "2027-01-15", "vm", "10:45-11:05", "Stijn en Joris", "Verbeke Thibo"],
  ["2027-01-15_Pawlikowska-Magdalena", "2027-01-15", "vm", "11:05-11:25", "Stijn en Joris", "Pawlikowska Magdalena"],
  ["2027-01-15_Vanthuyne-Jens", "2027-01-15", "vm", "11:25-11:45", "Stijn en Joris", "Vanthuyne Jens"],
  ["2027-01-15_Van-Durme-Rhune", "2027-01-15", "vm", "11:45-12:05", "Stijn en Joris", "Van Durme Rhune"],
  ["2027-01-15_Weng-Amalia", "2027-01-15", "nm", "13:00-13:20", "Stijn en Joris", "Weng Amalia"],
  ["2027-01-15_Gashi-Angjela", "2027-01-15", "nm", "13:20-13:40", "Stijn en Joris", "Gashi Angjela"],
  ["2027-01-15_Monballiu-Farah", "2027-01-15", "nm", "13:40-14:00", "Stijn en Joris", "Monballiu Farah"],
  ["2027-01-15_Braet-Lynn", "2027-01-15", "nm", "14:00-14:20", "Stijn en Joris", "Braet Lynn"],
  ["2027-01-15_Van-desteene-Maite", "2027-01-15", "nm", "14:20-14:40", "Stijn en Joris", "Van desteene Maïté"],
  ["2027-01-15_Van-Buggenhout-Iona", "2027-01-15", "nm", "15:15-15:35", "Stijn en Joris", "Van Buggenhout Iona"],
  ["2027-01-15_Cissoko-Djenab", "2027-01-15", "nm", "15:35-15:55", "Stijn en Joris", "Cissoko Djenab"],
  ["2027-01-15_Drieghe-Lore", "2027-01-15", "nm", "15:55-16:15", "Stijn en Joris", "Drieghe Lore"],
  ["2027-01-15_Peeters-Anna-Sofia-Anna", "2027-01-15", "nm", "16:15-16:35", "Stijn en Joris", "Peeters Anna Sofia (Anna)"]
];
