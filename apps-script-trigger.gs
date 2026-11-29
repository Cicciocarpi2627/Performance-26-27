/**
 * Controlla periodicamente se il file Excel su Google Drive e' stato modificato
 * (funziona sia se lo modifichi a mano dentro Sheets, sia se importi/sostituisci
 * il file intero — a differenza di un trigger "on edit", che si accorge solo
 * delle modifiche fatte a mano dentro l'interfaccia).
 *
 * Se rileva una modifica piu' recente dell'ultima registrata, avvisa GitHub
 * (repository_dispatch) cosi' il workflow di aggiornamento parte subito,
 * invece di aspettare l'orario schedulato.
 *
 * Va collegato a un TRIGGER A TEMPO (non "on edit") — vedi istruzioni.
 */

// ID dei file su Google Drive da controllare (GPS e Strength).
const FILE_IDS = [
  '1SSV6-NX8giie-vmdidY-Qd0E-UF24Pgn', // GPS
  '1TO1EJFeqRD4wlL3_mgxZ6auQ78kx44ox'  // Strength
];

function checkFileAndTrigger() {
  const props = PropertiesService.getScriptProperties();
  let changed = false;

  FILE_IDS.forEach(function (id) {
    const lastModified = DriveApp.getFileById(id).getLastUpdated().getTime();
    const key = 'LAST_MODIFIED_' + id;
    const lastKnown = props.getProperty(key);

    // Prima esecuzione per questo file: registra solo il timestamp.
    if (!lastKnown) {
      props.setProperty(key, lastModified.toString());
      console.log('Primo controllo ' + id + ': timestamp registrato.');
      return;
    }
    if (lastModified > parseInt(lastKnown, 10)) {
      changed = true;
      props.setProperty(key, lastModified.toString());
    }
  });

  if (!changed) return;

  const token = props.getProperty('GITHUB_TOKEN');
  if (!token) {
    console.error('GITHUB_TOKEN non impostato nelle Proprietà script.');
    return;
  }

  const url = 'https://api.github.com/repos/Cicciocarpi2627/Performance-26-27/dispatches';
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'Authorization': 'token ' + token, 'Accept': 'application/vnd.github+json' },
    payload: JSON.stringify({ event_type: 'drive-updated' }),
    muteHttpExceptions: true
  });
  console.log('File modificato, GitHub avvisato. Risposta:', response.getResponseCode(), response.getContentText());
}
