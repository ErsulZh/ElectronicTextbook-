// Classic script so a file selected before the module finishes loading isn't lost.
(function () {
  var input = document.getElementById('fileInput');
  var warning = document.getElementById('browserWarning');
  var pending, open;
  var timeout = setTimeout(function () { warning.hidden = false; }, 12000);
  function selected(file) {
    input.value = '';
    if (file && open) open(file);
    else if (file) pending = file;
  }
  input.onchange = function () { selected(input.files[0]); };
  if (input.files && input.files.length) selected(input.files[0]);
  document.addEventListener('keydown', function (event) {
    if ((event.key === 'Enter' || event.key === ' ') &&
        (event.target.id === 'openFile' || event.target.id === 'newFile')) {
      event.preventDefault();
      if (!event.repeat && !input.disabled) input.click();
    }
  });
  window.textbookPickerReady = function (handler) {
    clearTimeout(timeout);
    warning.hidden = true;
    open = handler;
    if (pending) { open(pending); pending = null; }
  };
}());
