// Builds the "On this page" outline from the page's h1, h2 and h3 headings.
(function () {
  var main = document.querySelector("main .wrap");
  var heads = main ? main.querySelectorAll("h1, h2, h3") : [];
  if (heads.length < 1) return;
  var nav = document.createElement("nav");
  nav.className = heads.length > 1 ? "toc" : "toc single";
  nav.setAttribute("aria-label", "On this page");
  nav.innerHTML = '<p class="toc-title">On this page</p>';
  var list = document.createElement("ul");
  var links = [];
  heads.forEach(function (h, i) {
    if (!h.id) h.id = h.tagName === "H1" ? "top" : "section-" + (i + 1);
    var copy = h.cloneNode(true);
    copy.querySelectorAll(".status").forEach(function (s) { s.remove(); });
    var li = document.createElement("li");
    li.className = { H1: "top", H2: "sec", H3: "sub" }[h.tagName];
    var a = document.createElement("a");
    a.href = "#" + h.id;
    a.textContent = copy.textContent.trim();
    li.appendChild(a);
    list.appendChild(li);
    links.push({ head: h, link: a });
  });
  nav.appendChild(list);
  main.insertBefore(nav, heads[1] || heads[0].nextSibling);

  // Mark the section being read.
  function update() {
    var current = links[0];
    links.forEach(function (x) { if (x.head.getBoundingClientRect().top < 120) current = x; });
    links.forEach(function (x) { x.link.classList.toggle("active", x === current); });
  }
  window.addEventListener("scroll", update, { passive: true });
  update();
})();
