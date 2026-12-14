var armed = false, busy = false;
var LOCAL = "https://localhost:3443";
Office.onReady(function () {
  document.getElementById('arm').addEventListener('click', arm);
  document.getElementById('close').addEventListener('click', closePane);
  document.addEventListener('paste', onPaste, true);
  arm();
});
function render(state) {
  var map = { idle: ['#8a8f98', 'Idle - click ? to arm'], armed: ['#19b36b', 'Ready - press Ctrl+V once'], busy: ['#f0a020', 'Working...'], done: ['#2b6cff', 'Inserted at end of document'], noimg: ['#e0443e', 'No image on the clipboard'], error: ['#e0443e', 'Something went wrong - see console'] };
  var m = map[state] || map.idle;
  document.getElementById('dot').style.background = m[0];
  document.getElementById('status').textContent = m[1];
}
function arm() { if (busy) return; armed = true; document.getElementById('catcher').focus(); render('armed'); }
function onPaste(e) {
  e.preventDefault(); document.getElementById('catcher').innerHTML = '';
  if (!armed || busy) return;
  var items = (e.clipboardData || window.clipboardData).items || [];
  var file = null;
  for (var i = 0; i < items.length; i++) { if (items[i].type && items[i].type.indexOf('image') === 0) { file = items[i].getAsFile(); break; } }
  if (!file) { render('noimg'); return; }
  armed = false; busy = true; render('busy');
  toBase64(file).then(function (b64) { return callServer(b64, file.type || 'image/png'); }).then(function (text) { return insertAtEnd(text); }).then(function () { render('done'); }).catch(function (err) { console.error(err); render('error'); }).then(function () { busy = false; });
}
function toBase64(file) { return new Promise(function (res, rej) { var r = new FileReader(); r.onload = function () { res(String(r.result).split(',')[1]); }; r.onerror = rej; r.readAsDataURL(file); }); }
function callServer(b64, mime) { return fetch(LOCAL + '/api/gemini', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ image: b64, mime: mime }) }).then(function (resp) { return resp.json().then(function (data) { if (!resp.ok || data.error) throw new Error(data.error || ('HTTP ' + resp.status)); return data.text || ''; }); }); }
function insertAtEnd(text) { return Word.run(function (context) { context.document.body.insertParagraph(text, Word.InsertLocation.end); return context.sync(); }); }
function closePane() { try { if (Office.addin && Office.addin.hide) Office.addin.hide(); } catch (e) {} }
