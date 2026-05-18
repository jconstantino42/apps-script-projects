function analyzeCallDurations() {
  var ss = SpreadsheetApp.openById('1fPxMHoHhzWUfx8bQdkWLQxLddosAgmdWiu3fi8yrcRY');
  var sheet = ss.getSheetByName('Tasks All Time');
  var data = sheet.getDataRange().getValues();
  var stats = { connected: [], voicemail: [], noAnswer: [] };
  var byBA = {};
  var byMonth = {};
  var totalOutbound = 0;
  for (var i = 1; i < data.length; i++) {
    var subject = String(data[i][3]);
    var connected = data[i][7];
    var disconnected = data[i][8];
    var name = String(data[i][0]);
    if (!subject.includes('Outbound')) continue;
    if (!connected || connected === '' || !disconnected || disconnected === '') continue;
    var connDate = new Date(connected);
    var discDate = new Date(disconnected);
    if (isNaN(connDate.getTime()) || isNaN(discDate.getTime())) continue;
    var durationSec = (discDate - connDate) / 1000;
    if (durationSec < 0 || durationSec > 7200) continue;
    var durationMin = durationSec / 60;
    totalOutbound++;
    var monthKey = Utilities.formatDate(connDate, 'America/Chicago', 'yyyy-MM');
    if (!byMonth[monthKey]) byMonth[monthKey] = { connected: [], voicemail: [], noAnswer: [] };
    if (!byBA[name]) byBA[name] = { connected: [], voicemail: [], noAnswer: [] };
    if (subject.includes('1. Connected')) {
      stats.connected.push(durationMin);
      byBA[name].connected.push(durationMin);
      byMonth[monthKey].connected.push(durationMin);
    } else if (subject.includes('Voicemail') || subject.includes('3.')) {
      stats.voicemail.push(durationMin);
      byBA[name].voicemail.push(durationMin);
      byMonth[monthKey].voicemail.push(durationMin);
    } else if (subject.includes('No Answer') || subject.includes('2.')) {
      stats.noAnswer.push(durationMin);
      byBA[name].noAnswer.push(durationMin);
      byMonth[monthKey].noAnswer.push(durationMin);
    }
  }
  function avg(arr) { return arr.length ? (arr.reduce(function(a,b){return a+b;},0)/arr.length).toFixed(2) : 'N/A'; }
  function med(arr) {
    if (!arr.length) return 'N/A';
    var s = arr.slice().sort(function(a,b){return a-b;});
    var m = Math.floor(s.length/2);
    return (s.length%2 ? s[m] : (s[m-1]+s[m])/2).toFixed(2);
  }
  Logger.log('=== CALL DURATION ANALYSIS (Full History) ===');
  Logger.log('Total outbound calls with Genesys data: ' + totalOutbound);
  Logger.log('Connected: ' + stats.connected.length + ' | avg=' + avg(stats.connected) + 'min | median=' + med(stats.connected) + 'min');
  Logger.log('Voicemail: ' + stats.voicemail.length + ' | avg=' + avg(stats.voicemail) + 'min | median=' + med(stats.voicemail) + 'min');
  Logger.log('No Answer: ' + stats.noAnswer.length + ' | avg=' + avg(stats.noAnswer) + 'min | median=' + med(stats.noAnswer) + 'min');
  Logger.log('=== BY MONTH ===');
  var months = Object.keys(byMonth).sort();
  for (var m = 0; m < months.length; m++) {
    var mo = months[m]; var md2 = byMonth[mo];
    Logger.log(mo + ' | Conn:' + md2.connected.length + ' avg=' + avg(md2.connected) + ' med=' + med(md2.connected) + ' | VM:' + md2.voicemail.length + ' | NA:' + md2.noAnswer.length);
  }
  Logger.log('=== BY BKA ===');
  var bas = Object.keys(byBA).sort();
  for (var b = 0; b < bas.length; b++) {
    var ba = bas[b]; var bd = byBA[ba];
    var total = bd.connected.length + bd.voicemail.length + bd.noAnswer.length;
    Logger.log(ba + ' | total=' + total + ' | conn=' + bd.connected.length + ' avg=' + avg(bd.connected) + 'min | VM=' + bd.voicemail.length + ' avg=' + avg(bd.voicemail) + 'min');
  }
}