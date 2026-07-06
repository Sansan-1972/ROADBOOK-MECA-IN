function convertirEnTimestamp(valeurDate, valeurHeure) {
  try {
    var dateObj = new Date();
    var dateTrouvee = false;

    if (valeurDate instanceof Date) {
      dateObj = new Date(valeurDate.getTime());
      dateTrouvee = true;
    } else if (typeof valeurDate === "string" && valeurDate.trim() !== "") {
      var cleanDate = valeurDate.split(" ")[0];
      var dp = cleanDate.split(/[/\-]/);
      if (dp.length >= 2) {
        var jour = parseInt(dp[0], 10);
        var mois = parseInt(dp[1], 10) - 1;
        var annee = dp.length >= 3 ? parseInt(dp[2], 10) : new Date().getFullYear();
        if (annee < 100) annee += 2000;
        dateObj = new Date(annee, mois, jour);
        dateTrouvee = true;
      }
    }

    if (!dateTrouvee) return Infinity;

    dateObj.setHours(0, 0, 0, 0);

    if (valeurHeure instanceof Date) {
      dateObj.setHours(valeurHeure.getHours(), valeurHeure.getMinutes(), 0);
    } else if (typeof valeurHeure === "string" && valeurHeure.trim() !== "") {
      var tp = valeurHeure.split(':');
      if (tp.length >= 2) dateObj.setHours(parseInt(tp[0], 10), parseInt(tp[1], 10), 0);
    } else if (typeof valeurHeure === "number") {
      var minutesTotales = Math.round(valeurHeure * 24 * 60);
      dateObj.setHours(Math.floor(minutesTotales / 60), minutesTotales % 60, 0);
    }

    return dateObj.getTime();
  } catch (e) {
    return Infinity;
  }
}

function formaterDateMoisHeure(ts) {
  if (ts === Infinity || isNaN(ts) || ts === 0) return "--/-- --:--";
  var d = new Date(ts);
  var jour = ("0" + d.getDate()).slice(-2);
  var mois = ("0" + (d.getMonth() + 1)).slice(-2);
  var h = ("0" + d.getHours()).slice(-2);
  var m = ("0" + d.getMinutes()).slice(-2);
  return jour + "/" + mois + " " + h + ":" + m;
}

function formaterJusteHeure(dateObj) {
  if (!dateObj || !(dateObj instanceof Date)) return "";
  var h = ("0" + dateObj.getHours()).slice(-2); var m = ("0" + dateObj.getMinutes()).slice(-2);
  return h + ":" + m;
}