document.addEventListener('DOMContentLoaded', function() {
  // Highlight active nav link
  var path = location.pathname;
  document.querySelectorAll('.sidebar nav a').forEach(function(a) {
    if (a.getAttribute('href') === path) a.classList.add('active');
  });

  // Month filter
  var sel = document.getElementById('mes-filter');
  if (sel) {
    sel.addEventListener('change', function() {
      var url = new URL(location.href);
      if (this.value) url.searchParams.set('mes', this.value);
      else url.searchParams.delete('mes');
      url.searchParams.delete('page');
      location.href = url.toString();
    });
  }

  // Cuenta filter (QR/MP)
  var csel = document.getElementById('cuenta-filter');
  if (csel) {
    csel.addEventListener('change', function() {
      var url = new URL(location.href);
      url.searchParams.set('cuenta', this.value);
      url.searchParams.delete('page');
      location.href = url.toString();
    });
  }
});
