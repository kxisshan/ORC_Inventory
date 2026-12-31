// Dropdowns with a "+ Add new…" option reveal a text box for the new value.
function newOption(sel) {
  var f = document.getElementById(sel.dataset.newfield);
  if (!f) return;
  if (sel.value === '__new__') { f.classList.remove('hidden'); f.focus(); }
  else { f.classList.add('hidden'); f.value = ''; }
}
// "You:" name picker in the top bar.
function whoChanged(sel) {
  if (sel.value === '__new__') {
    var f = document.getElementById('who_new');
    f.classList.remove('hidden'); f.focus();
  } else { sel.form.submit(); }
}
// Instrument-only fields are hidden for parts.
function kindChanged() {
  var r = document.querySelector('input[name=kind]:checked');
  var instr = r && r.value === 'instrument';
  document.querySelectorAll('.instr-only').forEach(function (e) { e.style.display = instr ? '' : 'none'; });
}
document.addEventListener('DOMContentLoaded', function () {
  if (document.querySelector('input[name=kind]')) kindChanged();
  document.querySelectorAll('select[data-newfield]').forEach(function (select) {
    newOption(select);
  });
});
