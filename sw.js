// Service worker do Fluxo da loja.
// Guarda a "casca" do app (página, manifest e ícones) para que ele abra
// mesmo sem internet e mostre o aviso de "Sem internet" em vez de uma tela de erro.
// Ao mudar qualquer arquivo abaixo, aumente a versão para atualizar o cache.
var VERSAO = "fluxo-loja-v2";
var ARQUIVOS = [
  "./",
  "./index.html",
  "./manifest.json",
  "./icone-180.png",
  "./icone-192.png",
  "./icone-512.png"
];

self.addEventListener("install", function (event) {
  event.waitUntil(
    caches.open(VERSAO).then(function (cache) { return cache.addAll(ARQUIVOS); })
      .then(function () { return self.skipWaiting(); })
  );
});

self.addEventListener("activate", function (event) {
  event.waitUntil(
    caches.keys().then(function (nomes) {
      return Promise.all(nomes.filter(function (n) { return n !== VERSAO; })
        .map(function (n) { return caches.delete(n); }));
    }).then(function () { return self.clients.claim(); })
  );
});

self.addEventListener("fetch", function (event) {
  var req = event.request;
  if (req.method !== "GET") return;
  var url = new URL(req.url);
  // Só cuida dos arquivos deste site; o Apps Script segue direto pela internet.
  if (url.origin !== self.location.origin) return;
  // A pasta painel/ é outro app (Vendas e metas): o Fluxo não mexe nela.
  if (url.pathname.indexOf("/painel/") >= 0) return;

  if (req.mode === "navigate") {
    // Página: tenta a internet primeiro (para pegar atualizações) e usa o cache se estiver offline.
    event.respondWith(
      fetch(req).then(function (resp) {
        var copia = resp.clone();
        caches.open(VERSAO).then(function (cache) { cache.put("./index.html", copia); });
        return resp;
      }).catch(function () {
        return caches.match("./index.html").then(function (r) { return r || caches.match("./"); });
      })
    );
    return;
  }

  // Demais arquivos (ícones, manifest): cache primeiro.
  event.respondWith(
    caches.match(req).then(function (r) { return r || fetch(req); })
  );
});
