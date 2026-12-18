(function () {
  var input = document.getElementById('blog-search');
  var results = document.getElementById('search-results');
  if (!input || !results) return;
  var posts = null;
  input.addEventListener('input', function () {
    var q = input.value.trim().toLowerCase();
    if (!q) { results.innerHTML = ''; return; }
    var render = function () {
      results.innerHTML = posts
        .filter(function (p) {
          return (p.title + ' ' + p.content + ' ' + p.tags.join(' ') + ' ' + p.categories.join(' '))
            .toLowerCase().indexOf(q) !== -1;
        })
        .slice(0, 20)
        .map(function (p) {
          return '<li><a href="' + p.url + '">' + p.title + '</a> <span class="meta">' + p.date + '</span></li>';
        })
        .join('') || '<li class="meta">No posts found.</li>';
    };
    if (posts) { render(); return; }
    fetch('search.json')
      .then(function (r) { return r.json(); })
      .then(function (data) { posts = data; render(); });
  });
})();
