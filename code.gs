function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('SAID MAHBOUB SMART DASHBOARD')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getDashboardData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Suivi');
  
  if (!sheet) {
    return { logs: [], stats: {}, analysis: "La feuille 'Suivi' est introuvable." };
  }
  
  var rows = sheet.getDataRange().getValues();
  var headers = rows.shift();
  
  rows.sort((a, b) => new Date(a[0]) - new Date(b[0]));
  
  var totalSacs = rows.length;
  var totalObjectif = 176;
  var pctAvancement = ((totalSacs / totalObjectif) * 100).toFixed(1);
  var totalVolume = (totalSacs * 3.6).toFixed(1);
  
  var uniqueDates = {};
  var axeStats = { "Axe J-E": 0, "Axe E-F": 0, "Axe F-I": 0 };
  var contraintesStats = {};
  var evolutionJours = {};
  
  rows.forEach(function(r) {
    if (!r[0]) return;
    var d = new Date(r[0]);
    var dateKey = d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
    uniqueDates[dateKey] = true;
    
    if (axeStats[r[1]] !== undefined) axeStats[r[1]]++;
    
    if (r[5]) {
      var splitC = r[5].split(',');
      splitC.forEach(c => {
        var cleanC = c.trim();
        if (cleanC) contraintesStats[cleanC] = (contraintesStats[cleanC] || 0) + 1;
      });
    }
    
    evolutionJours[dateKey] = (evolutionJours[dateKey] || 0) + 1;
  });
  
  var joursTravailles = Object.keys(uniqueDates).length;
  var prodMoyenne = joursTravailles > 0 ? (totalSacs / joursTravailles).toFixed(1) : 0;
  
  var dateFinEstimee = "N/A";
  if (prodMoyenne > 0 && totalSacs < totalObjectif) {
    var sacsRestants = totalObjectif - totalSacs;
    var joursRestants = Math.ceil(sacsRestants / prodMoyenne);
    var finDate = new Date();
    finDate.setDate(finDate.getDate() + joursRestants);
    dateFinEstimee = String(finDate.getDate()).padStart(2, '0') + '/' + String(finDate.getMonth()+1).padStart(2, '0') + '/' + finDate.getFullYear();
  } else if (totalSacs >= totalObjectif) {
    dateFinEstimee = "Terminé";
  }

  var formattedLogs = rows.map(r => {
    var d = new Date(r[0]);
    var dateStr = String(d.getDate()).padStart(2, '0') + '/' + String(d.getMonth()+1).padStart(2, '0') + '/' + d.getFullYear();
    return [dateStr, r[1], r[2], r[3], r[4], r[5], r[6]];
  }).reverse();
  
  var sortedDates = Object.keys(evolutionJours).sort((a,b) => new Date(a) - new Date(b));
  var labelEvolution = [];
  var dataJournaliere = [];
  var dataCumulee = [];
  var cumul = 0;
  
  sortedDates.forEach(dk => {
    var p = dk.split('-');
    labelEvolution.push(p[2] + '/' + p[1]);
    dataJournaliere.push(evolutionJours[dk]);
    cumul += evolutionJours[dk];
    dataCumulee.push(cumul);
  });
  
  var analysisText = genererAnalyse(pctAvancement, axeStats, prodMoyenne, dateFinEstimee);

  return {
    logs: formattedLogs,
    kpis: {
      totalSacs: totalSacs,
      totalVolume: totalVolume,
      pctAvancement: pctAvancement,
      prodMoyenne: prodMoyenne,
      joursTravailles: joursTravailles,
      dateFinEstimee: dateFinEstimee
    },
    axeStats: axeStats,
    contraintesStats: contraintesStats,
    chartsEvolution: { labels: labelEvolution, journalier: dataJournaliere, cumule: dataCumulee },
    analysis: analysisText
  };
}

function genererAnalyse(pct, axeStats, moy, fin) {
  if (axeStats["Axe J-E"] === 0 && axeStats["Axe E-F"] === 0 && axeStats["Axe F-I"] === 0) {
    return "Aucune donnée enregistrée pour le moment. En attente du démarrage du coulage sur le Poste 6.";
  }
  var avancementGlobal = "Avancement global de " + pct + "%. ";
  var maxAxe = ""; var maxVal = -1;
  var minAxe = ""; var minVal = 999;
  
  var targets = { "Axe J-E": 104, "Axe E-F": 42, "Axe F-I": 30 };
  
  for (var axe in axeStats) {
    var ratio = axeStats[axe] / targets[axe];
    if (ratio > maxVal) { maxVal = ratio; maxAxe = axe; }
    if (ratio < minVal) { minVal = ratio; minAxe = axe; }
  }
  
  var txtAxeMax = maxAxe + " est le plus avancé géométriquement. ";
  var txtAxeMin = minAxe !== maxAxe ? minAxe + " présente un retard ou est moins avancé. " : "";
  var txtMoy = "Production moyenne constatée de " + moy + " sacs/jour. ";
  var txtFin = "Fin estimée des travaux le " + fin + ".";
  
  return avancementGlobal + txtAxeMax + txtAxeMin + txtMoy + txtFin;
}

function enregistrerPose(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Suivi');
  var sections = data.sections.split(',');
  
  sections.forEach(function(sec) {
    var cleanSec = sec.trim();
    var idUnique = data.axe + "-" + data.niveau + "-" + cleanSec;
    
    var dataRange = sheet.getDataRange().getValues();
    var doublon = false;
    for (var i = 1; i < dataRange.length; i++) {
      if (dataRange[i][6] === idUnique) { doublon = true; break; }
    }
    
    if (!doublon) {
      sheet.appendRow([
        new Date(data.date),
        data.axe,
        cleanSec,
        data.niveau,
        3.6,
        data.contraintes,
        idUnique
      ]);
    }
  });
  return getDashboardData();
}

function supprimerEntree(idUnique) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Suivi');
  var data = sheet.getDataRange().getValues();
  for (var i = data.length - 1; i >= 1; i--) {
    if (data[i][6] === idUnique) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  return getDashboardData();
}