/* ==========================================================
   NEXUS PEPTIDES — catalog, cart and order request
   Data comes from data/catalogo.js (generated from produtos.xlsx)
   ========================================================== */
(function () {
  "use strict";

  // Never run inside another site's frame (protects against click-hijacking pages).
  try { if (window.top !== window.self) { document.documentElement.style.display = "none"; window.top.location = window.self.location.href; return; } }
  catch (x) { document.documentElement.style.display = "none"; return; }

  var CFG = window.NEXUS_CONFIG || {};
  var PRODUCTS = Array.isArray(window.NEXUS_PRODUCTS) ? window.NEXUS_PRODUCTS : [];
  var BY_ID = {};
  PRODUCTS.forEach(function (p) { BY_ID[p.id] = p; });

  /* ---------- helpers ---------- */
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  var money = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD" });
  function fmt(n) { return money.format(n || 0); }
  var store = {
    get: function (k, d) { try { var v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
    set: function (k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* storage unavailable */ } }
  };
  var toastTimer;
  function toast(msg) {
    var t = $("#toast"); t.textContent = msg; t.classList.add("show");
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.classList.remove("show"); }, 2200);
  }

  /* ---------- category palette ---------- */
  var PALETTE = {
    "Metabolic Research":       ["#f6c9d6", "#fbe9ef"],
    "GH Axis":                  ["#cfdcf7", "#eaf1fc"],
    "Tissue Research":          ["#c4e8e0", "#e6f5f2"],
    "Skin Science":             ["#f1cfe3", "#fbeaf3"],
    "Neuro & Endocrine":        ["#d9cdf5", "#efe9fc"],
    "Longevity & Mitochondria": ["#f8d9c4", "#fdefe5"],
    "Lab Essentials":           ["#e2dfeb", "#f3f1f7"]
  };
  var EXTRA = [["#e8d3f3", "#f6ecfb"], ["#cfe7f5", "#ebf5fb"], ["#f5e1c9", "#fcf3e8"], ["#d3ecd5", "#ecf7ed"]];
  var extraIdx = 0;
  function colors(cat) {
    if (!PALETTE[cat]) { PALETTE[cat] = EXTRA[extraIdx % EXTRA.length]; extraIdx++; }
    return PALETTE[cat];
  }

  /* ---------- vial / bottle illustration ---------- */
  var uid = 0;
  function wrapName(name) {
    var words = String(name).replace(/\s*\+\s*/g, " + ").split(/\s+/);
    var lines = [], cur = "";
    words.forEach(function (w) {
      if (!cur) cur = w;
      else if ((cur + " " + w).length <= 11) cur += " " + w;
      else { lines.push(cur); cur = w; }
    });
    if (cur) lines.push(cur);
    if (lines.length > 3) { lines = lines.slice(0, 3); lines[2] = lines[2].replace(/.?$/, "…"); }
    return lines;
  }
  function vialSVG(name, size, cat) {
    var c = colors(cat)[0];
    var id = "v" + (++uid);
    var isBottle = /\bML\b/i.test(size || "") && !/water/i.test(name);
    var lines = wrapName(name);
    var longest = Math.max.apply(null, lines.map(function (l) { return l.length; }));
    var labelW = isBottle ? 52 : 66;
    var fs = Math.max(7, Math.min(12.5, labelW / (0.68 * longest)));
    var ly = isBottle ? 150 : 140;
    var start = ly - ((lines.length - 1) * fs * 1.1) / 2;
    var text = lines.map(function (l, i) {
      return '<text x="60" y="' + (start + i * fs * 1.1).toFixed(1) + '" text-anchor="middle" font-family="Outfit,Arial,sans-serif" font-weight="600" font-size="' + fs.toFixed(1) + '" fill="#0b214f">' + esc(l) + "</text>";
    }).join("");
    var defs =
      '<defs>' +
      '<linearGradient id="' + id + 'm" x1="0" x2="1"><stop offset="0" stop-color="#b9bccb"/><stop offset=".35" stop-color="#f4f5f9"/><stop offset=".6" stop-color="#d3d6e0"/><stop offset="1" stop-color="#9ea2b4"/></linearGradient>' +
      '<linearGradient id="' + id + 'g" x1="0" x2="1"><stop offset="0" stop-color="#ffffff" stop-opacity=".55"/><stop offset=".5" stop-color="#ffffff" stop-opacity=".9"/><stop offset="1" stop-color="#e9e6f2" stop-opacity=".7"/></linearGradient>' +
      '<linearGradient id="' + id + 'l" x1="0" x2="1"><stop offset="0" stop-color="' + c + '"/><stop offset=".5" stop-color="' + c + '" stop-opacity=".82"/><stop offset="1" stop-color="' + c + '"/></linearGradient>' +
      '</defs>';
    var body;
    if (isBottle) {
      body =
        '<rect x="44" y="4" width="32" height="34" rx="14" fill="#f3f1f8" stroke="#d9d5e6"/>' +
        '<rect x="36" y="34" width="48" height="26" rx="5" fill="url(#' + id + 'm)"/>' +
        '<path d="M30 70q0-12 12-12h36q12 0 12 12v138q0 10-10 10H40q-10 0-10-10z" fill="url(#' + id + 'g)" stroke="#d8d3e8"/>' +
        '<rect x="30" y="100" width="60" height="96" fill="url(#' + id + 'l)"/>';
    } else {
      body =
        '<rect x="30" y="6" width="60" height="30" rx="9" fill="url(#' + id + 'm)"/>' +
        '<rect x="34" y="34" width="52" height="16" rx="3" fill="url(#' + id + 'm)" opacity=".9"/>' +
        '<rect x="42" y="48" width="36" height="12" fill="#eeedf4" stroke="#dcd8e8"/>' +
        '<path d="M22 78q0-18 18-18h40q18 0 18 18v122q0 16-16 16H38q-16 0-16-16z" fill="url(#' + id + 'g)" stroke="#d8d3e8"/>' +
        '<rect x="22" y="96" width="76" height="92" fill="url(#' + id + 'l)"/>';
    }
    var lx = isBottle ? 30 : 22, lw = isBottle ? 60 : 76;
    var brandY = isBottle ? 114 : 110;
    var pillY = isBottle ? 178 : 170;
    var sizeTxt = esc(size || "");
    var pw = Math.max(30, sizeTxt.length * 5.6 + 14);
    return '<svg viewBox="0 0 120 222" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="' + esc(name + " " + (size || "")) + '">' +
      defs + body +
      '<text x="60" y="' + brandY + '" text-anchor="middle" font-family="Outfit,Arial,sans-serif" font-size="7" letter-spacing="2.4" fill="#0b214f" opacity=".7">NEXUS</text>' +
      text +
      '<rect x="' + (60 - pw / 2) + '" y="' + (pillY - 9) + '" width="' + pw + '" height="13" rx="6.5" fill="#0b214f"/>' +
      '<text x="60" y="' + (pillY + 0.6) + '" text-anchor="middle" font-family="Outfit,Arial,sans-serif" font-weight="500" font-size="7.4" fill="#fff">' + sizeTxt + '</text>' +
      '<rect x="' + (lx + 7) + '" y="70" width="5" height="' + (isBottle ? 138 : 132) + '" rx="2.5" fill="#fff" opacity=".55"/>' +
      '<rect x="' + lx + '" y="' + (isBottle ? 100 : 96) + '" width="' + lw + '" height="1" fill="#0b214f" opacity=".06"/>' +
      '</svg>';
  }
  function mediaHTML(p, v) {
    if (v && v.img && /^(assets|imagens_produtos)\/[A-Za-z0-9._%\-\/]+$/.test(v.img))
      return '<img class="photo" src="' + esc(v.img) + '" alt="' + esc(p.name + " " + v.size) + '" loading="lazy" decoding="async" width="900" height="900">';
    return vialSVG(p.name, v ? v.size : "", p.category);
  }

  /* ---------- product helpers ---------- */
  var STATUS_LABEL = { available: "Available", soon: "Coming soon", soldout: "Sold out" };
  function defaultVariant(p) {
    for (var i = 0; i < p.variants.length; i++) if (p.variants[i].status === "available") return i;
    return 0;
  }
  function isAvailable(p) { return p.variants.some(function (v) { return v.status === "available"; }); }
  function minPrice(p) {
    var av = p.variants.filter(function (v) { return v.status === "available"; });
    var list = av.length ? av : p.variants;
    return Math.min.apply(null, list.map(function (v) { return v.price; }));
  }
  var selected = {}; // product id -> variant index
  function sel(p) { if (selected[p.id] == null) selected[p.id] = defaultVariant(p); return selected[p.id]; }

  function priceHTML(v) {
    var h = "<strong>" + fmt(v.price) + "</strong>";
    if (v.promoPct > 0 && v.priceOriginal > v.price) h += "<s>" + fmt(v.priceOriginal) + "</s>";
    return h;
  }
  function tagHTML(v) {
    var h = "";
    if (v.status === "soon") h += '<span class="tag tag--soon">Coming soon</span>';
    else if (v.status === "soldout") h += '<span class="tag tag--out">Sold out</span>';
    if (v.promoPct > 0 && v.status === "available") h += '<span class="tag tag--sale">−' + Math.round(v.promoPct) + "%</span>";
    return h;
  }
  function sizesHTML(p, idx) {
    if (p.variants.length < 2) return '<div class="sizes"><span class="size" aria-pressed="true">' + esc(p.variants[0].size || "—") + "</span></div>";
    return '<div class="sizes">' + p.variants.map(function (v, i) {
      return '<button type="button" class="size' + (v.status !== "available" ? " is-off" : "") + '" data-size="' + i + '" aria-pressed="' + (i === idx) + '" title="' + esc(STATUS_LABEL[v.status]) + '">' + esc(v.size || "—") + "</button>";
    }).join("") + "</div>";
  }

  function cardHTML(p, i) {
    var idx = sel(p), v = p.variants[idx], col = colors(p.category);
    var canAdd = v.status === "available";
    return '<article class="card" data-id="' + esc(p.id) + '" style="--c:' + col[1] + ";animation-delay:" + Math.min(i * 35, 420) + 'ms">' +
      '<div class="card__media" data-open>' + tagHTML(v) + mediaHTML(p, v) + "</div>" +
      '<div class="card__body">' +
      '<span class="card__cat">' + esc(p.category) + "</span>" +
      '<button type="button" class="card__name" data-open>' + esc(p.name) + "</button>" +
      sizesHTML(p, idx) +
      '<div class="card__foot"><div class="price">' + priceHTML(v) + "</div>" +
      '<button type="button" class="add" data-add ' + (canAdd ? "" : "disabled") + ' aria-label="Add ' + esc(p.name + " " + v.size) + ' to cart"><svg viewBox="0 0 24 24"><path d="M12 5v14M5 12h14"/></svg></button></div>' +
      (canAdd ? "" : '<span class="status-note">' + esc(STATUS_LABEL[v.status]) + " — contact us for updates</span>") +
      "</div></article>";
  }
  function refreshCard(card) {
    var p = BY_ID[card.getAttribute("data-id")]; if (!p) return;
    var tmp = document.createElement("div"); tmp.innerHTML = cardHTML(p, 0);
    var n = tmp.firstChild; n.style.animation = "none";
    card.replaceWith(n);
  }

  /* ---------- catalog filters ---------- */
  var state = { q: "", cat: "All", onlyAv: false, sort: "az" };
  var categories = [];
  PRODUCTS.forEach(function (p) { if (categories.indexOf(p.category) < 0) categories.push(p.category); });

  function norm(s) { return String(s || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9+]+/g, " ").trim(); }
  function filtered() {
    var q = norm(state.q);
    var list = PRODUCTS.filter(function (p) {
      if (state.cat !== "All" && p.category !== state.cat) return false;
      if (state.onlyAv && !isAvailable(p)) return false;
      if (q) {
        var hay = norm(p.name + " " + p.category + " " + p.description + " " + p.variants.map(function (v) { return v.size; }).join(" "));
        var compact = hay.replace(/ /g, "");
        return q.split(" ").every(function (t) { return hay.indexOf(t) >= 0 || compact.indexOf(t) >= 0; });
      }
      return true;
    });
    list.sort(function (a, b) {
      if (state.sort === "price-asc") return minPrice(a) - minPrice(b);
      if (state.sort === "price-desc") return minPrice(b) - minPrice(a);
      return a.name.localeCompare(b.name, "en", { sensitivity: "base", numeric: true });
    });
    return list;
  }
  function renderCatalog() {
    var list = filtered();
    $("#catalogGrid").innerHTML = list.map(cardHTML).join("");
    $("#emptyState").hidden = list.length > 0;
    $$("#catChips .chip").forEach(function (c) { c.setAttribute("aria-selected", String(c.getAttribute("data-cat") === state.cat)); });
  }
  function renderChips() {
    var count = function (cat) { return PRODUCTS.filter(function (p) { return cat === "All" || p.category === cat; }).length; };
    $("#catChips").innerHTML = ["All"].concat(categories).map(function (c) {
      return '<button type="button" class="chip" role="tab" data-cat="' + esc(c) + '" aria-selected="' + (c === state.cat) + '">' + esc(c) + "<small>" + count(c) + "</small></button>";
    }).join("");
    $("#catTiles").innerHTML = categories.map(function (c) {
      return '<button type="button" class="cat-tile" data-cat="' + esc(c) + '" style="--c:' + colors(c)[0] + '"><b>' + esc(c) + "</b><small>" + count(c) + (count(c) === 1 ? " compound" : " compounds") + "</small></button>";
    }).join("");
  }
  function renderFeatured() {
    var list = PRODUCTS.filter(function (p) { return p.featured; });
    var sec = $("#featured");
    if (!list.length) { sec.hidden = true; return; }
    $("#featuredGrid").innerHTML = list.slice(0, 8).map(cardHTML).join("");
  }

  /* ---------- hero / static content ---------- */
  function renderStatic() {
    var ann = (CFG.announcements && CFG.announcements.length) ? CFG.announcements : ["The Nexus Collection", "Research use only"];
    var row = ann.map(function (a) { return "<span>" + esc(a) + "</span>"; }).join("");
    var reps = Math.max(2, Math.ceil(8 / ann.length));
    var half = ""; for (var i = 0; i < reps; i++) half += row;
    $("#announceTrack").innerHTML = half + half;

    if (CFG.heroTitle) {
      var t = String(CFG.heroTitle), k = t.indexOf(",");
      $("#heroTitle").innerHTML = k > 0 ? esc(t.slice(0, k + 1)) + " <em>" + esc(t.slice(k + 1).trim()) + "</em>" : esc(t);
    }
    $("#heroText").textContent = CFG.heroText || "";
    $("#factCount").textContent = String(PRODUCTS.length);

    var picks = PRODUCTS.filter(function (p) { return p.featured; });
    if (picks.length < 4) picks = picks.concat(PRODUCTS.filter(function (p) { return !p.featured; })).slice(0, 4);
    $("#heroVials").innerHTML = picks.slice(0, 4).map(function (p, i) {
      var v = p.variants[defaultVariant(p)];
      var art = v.img ? '<img class="photo" src="' + esc(v.img) + '" alt="" decoding="async" width="900" height="900">' : vialSVG(p.name, v.size, p.category);
      return '<div class="hv hv--' + (i + 1) + (v.img ? " hv--photo" : "") + '">' + art + "</div>";
    }).join("");

    var links = [];
    var ico = {
      wa: '<svg viewBox="0 0 24 24"><path d="M20 12a8 8 0 0 1-11.6 7.1L4 20l1-4.2A8 8 0 1 1 20 12z"/></svg>',
      ph: '<svg viewBox="0 0 24 24"><path d="M5 4h4l2 5-2.5 1.5a11 11 0 0 0 5 5L15 13l5 2v4a2 2 0 0 1-2 2A16 16 0 0 1 3 6a2 2 0 0 1 2-2"/></svg>',
      em: '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/></svg>',
      sms: '<svg viewBox="0 0 24 24"><path d="M4 5h16v11H9l-5 4z"/><path d="M8 10.5h8"/></svg>',
      tg: '<svg viewBox="0 0 24 24"><path d="m21 4-18 7 6 2 2 6 3-4 5 4z"/><path d="m9 13 8-6"/></svg>',
      ig: '<svg viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="5"/><circle cx="12" cy="12" r="4"/><circle cx="17.5" cy="6.5" r=".6"/></svg>'
    };
    function link(href, icon, label, value, ext) {
      return '<a class="contact-link" href="' + esc(href) + '"' + (ext ? ' target="_blank" rel="noopener"' : "") + "><span>" + icon + "</span><span><small>" + esc(label) + "</small><b>" + esc(value) + "</b></span></a>";
    }
    if (CFG.whatsapp) links.push(link("https://wa.me/" + CFG.whatsapp + "?text=" + encodeURIComponent("Hello Nexus Peptides! I have a question about your research compounds."), ico.wa, "WhatsApp", CFG.phone || "+" + CFG.whatsapp, true));
    if (CFG.phone) links.push(link("tel:" + String(CFG.phone).replace(/[^\d+]/g, ""), ico.ph, "Phone", CFG.phone));
    if (CFG.email) links.push(link("mailto:" + CFG.email, ico.em, "Email", CFG.email));
    if (CFG.instagram) links.push(link("https://instagram.com/" + encodeURIComponent(CFG.instagram), ico.ig, "Instagram", "@" + CFG.instagram, true));
    if (CFG.sms) links.push(link("sms:" + CFG.sms, ico.sms, "Text message (SMS)", CFG.sms));
    if (CFG.telegram) links.push(link("https://t.me/" + CFG.telegram, ico.tg, "Telegram", CFG.telegram.charAt(0) === "+" ? CFG.telegram : "@" + CFG.telegram, true));
    $("#contactLinks").innerHTML = links.join("");

    // floating buttons
    var hello = "Hello Nexus Peptides! I have a question about your research compounds.";
    if (CFG.sms) {
      // "?&body=" works on both iOS and Android
      $("#fabSms").href = "sms:" + CFG.sms + "?&body=" + encodeURIComponent(hello); $("#fabSms").hidden = false;
    }
    if (CFG.whatsapp) { $("#fabWa").href = "https://wa.me/" + CFG.whatsapp + "?text=" + encodeURIComponent(hello); $("#fabWa").hidden = false; }
    if (CFG.telegram) { $("#fabTg").href = "https://t.me/" + CFG.telegram; $("#fabTg").hidden = false; }
    $("#footerPhone").textContent = CFG.phone || "";
    $("#year").textContent = String(new Date().getFullYear());
    if (CFG.updatedAt) $("#updatedAt").textContent = "Catalog updated " + CFG.updatedAt;
  }

  /* ---------- modal ---------- */
  var modalState = { id: null, qty: 1 }, lastFocus = null;
  function openLayer(el) {
    lastFocus = document.activeElement; el.hidden = false; document.body.classList.add("locked");
    var f = el.querySelector("[data-close], button, input"); if (f) f.focus({ preventScroll: true });
  }
  function closeLayer(el) {
    el.hidden = true;
    if ($("#productModal").hidden && $("#cartDrawer").hidden && $("#gate").hidden) document.body.classList.remove("locked");
    if (lastFocus && lastFocus.focus) lastFocus.focus({ preventScroll: true });
  }
  function renderModal() {
    var p = BY_ID[modalState.id]; if (!p) return;
    var idx = sel(p), v = p.variants[idx], col = colors(p.category);
    var media = $("#pmMedia"); media.style.setProperty("--c", col[1]); media.innerHTML = mediaHTML(p, v);
    $("#pmCat").textContent = p.category;
    $("#pmName").textContent = p.name;
    $("#pmDesc").textContent = p.description || "";
    $("#pmDesc").hidden = !p.description;
    $("#pmSizes").innerHTML = sizesHTML(p, idx).replace(/^<div class="sizes">|<\/div>$/g, "");
    $("#pmPrice").innerHTML = priceHTML(v) + '<span class="status-note">' + esc(STATUS_LABEL[v.status]) + "</span>";
    $("#pmQtyVal").textContent = String(modalState.qty);
    var add = $("#pmAdd"); add.disabled = v.status !== "available";
    add.textContent = v.status === "available" ? "Add to cart — " + fmt(v.price * modalState.qty) : STATUS_LABEL[v.status];
    var coa = $("#pmCoa");
    if (v.coa && (/^https?:\/\/[^\s"'<>]+$/i.test(v.coa) || /^certificados\/[A-Za-z0-9._%~\-]+$/.test(v.coa))) { coa.href = v.coa; coa.hidden = false; } else { coa.hidden = true; coa.removeAttribute("href"); }
  }
  function openModal(id) {
    modalState = { id: id, qty: 1 }; renderModal(); openLayer($("#productModal"));
  }

  /* ---------- cart ---------- */
  // The saved cart is re-checked on every visit: only known products and sizes,
  // with a whole-number quantity from 1 to 99. Anything else is thrown away.
  var cart = (function () {
    var saved = store.get("nexus_cart", []), out = [];
    if (!Array.isArray(saved)) return out;
    saved.slice(0, 200).forEach(function (it) {
      if (!it || typeof it.id !== "string" || typeof it.size !== "string" || typeof it.qty !== "number") return;
      if (!Object.prototype.hasOwnProperty.call(BY_ID, it.id)) return;
      var v = BY_ID[it.id].variants.filter(function (x) { return x.size === it.size; })[0];
      var qty = Math.floor(it.qty);
      if (!v || v.status !== "available" || !(qty >= 1)) return;
      if (out.some(function (x) { return x.id === it.id && x.size === v.size; })) return;
      out.push({ id: it.id, size: v.size, qty: Math.min(99, qty) });
    });
    return out;
  })();
  function findVariant(it) {
    var p = BY_ID[it.id]; return p ? p.variants.filter(function (x) { return x.size === it.size; })[0] : null;
  }
  function saveCart() { store.set("nexus_cart", cart); renderCart(); }
  function addToCart(id, idx, qty) {
    var p = BY_ID[id]; if (!p) return;
    var v = p.variants[idx]; if (!v || v.status !== "available") return;
    var it = cart.filter(function (x) { return x.id === id && x.size === v.size; })[0];
    if (it) it.qty = Math.min(99, it.qty + qty); else cart.push({ id: id, size: v.size, qty: qty });
    saveCart();
    var b = $("#cartCount"); b.classList.remove("pop"); void b.offsetWidth; b.classList.add("pop");
    toast(p.name + " " + v.size + " added to cart");
  }
  function cartTotal() {
    return cart.reduce(function (s, it) { var v = findVariant(it); return s + (v ? v.price * it.qty : 0); }, 0);
  }
  function renderCart() {
    var n = cart.reduce(function (s, it) { return s + it.qty; }, 0);
    var b = $("#cartCount"); b.textContent = String(n); b.hidden = n === 0;
    $("#cartBar").hidden = n === 0;
    $("#cartBarCount").textContent = String(n);
    $("#cartBarTotal").textContent = fmt(cartTotal());
    document.body.classList.toggle("has-cartbar", n > 0);
    var box = $("#cartItems");
    if (!cart.length) {
      box.innerHTML = '<div class="cart-empty"><em>Your cart is empty</em>Browse the library to add research compounds.</div>';
      $("#cartFoot").hidden = true; return;
    }
    $("#cartFoot").hidden = false;
    box.innerHTML = cart.map(function (it, i) {
      var p = BY_ID[it.id], v = findVariant(it);
      return '<div class="ci" data-i="' + i + '"><div class="ci__img" style="--c:' + colors(p.category)[1] + '">' + mediaHTML(p, v) + "</div>" +
        "<div><b>" + esc(p.name) + "</b><small>" + esc(v.size) + " · " + fmt(v.price) + "</small></div>" +
        '<div class="ci__right"><strong>' + fmt(v.price * it.qty) + "</strong>" +
        '<div class="qty"><button type="button" data-cq="-1" aria-label="Decrease">−</button><span>' + it.qty + '</span><button type="button" data-cq="1" aria-label="Increase">+</button></div>' +
        '<button type="button" class="ci__rm" data-rm>Remove</button></div></div>';
    }).join("");
    $("#cartTotal").textContent = fmt(cartTotal());
    if (F.zip) updateSendButtons();
  }

  /* ==========================================================
     CHECKOUT — sanitising, validation, ZIP lookup, 3 channels
     Nothing the customer types is ever inserted as HTML: values are
     filtered while typing, re-validated on send, and only travel
     inside encodeURIComponent() or textContent.
     ========================================================== */
  var ZIP_API = "https://api.zippopotam.us/us/";
  // If the ZIP service itself is down (not "ZIP not found"), let the customer
  // type city/state by hand and flag the order "ZIP not verified".
  // Set to false to block the order until the service answers.
  var ZIP_ALLOW_UNVERIFIED_WHEN_OFFLINE = true;
  var US_STATES = "AL AK AZ AR CA CO CT DE DC FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV NH NJ NM NY NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY AS GU MP PR VI AA AE AP".split(" ");

  // control chars, zero-width and bidi-override characters (used to disguise text)
  var INVISIBLE = /[\u0000-\u001F\u007F-\u009F\u00AD\u200B-\u200F\u2028\u2029\u202A-\u202E\u2060-\u206F\uFEFF]/g;
  var ALLOW = {
    name:   /[^\p{L}\p{M} .'\-]/gu,
    city:   /[^\p{L}\p{M} .'\-]/gu,
    street: /[^\p{L}\p{M}0-9 #.,'\-\/&]/gu,
    apt:    /[^\p{L}\p{M}0-9 #.,'\-\/]/gu,
    email:  /[^A-Za-z0-9.!#$%&'*+\/=?^_`{|}~@\-]/g,
    phone:  /[^0-9+()\-. ]/g,
    zip:    /[^0-9\-]/g,
    state:  /[^A-Za-z]/g
  };
  var MAXLEN = { name: 80, city: 50, street: 100, apt: 40, email: 120, phone: 16, zip: 10, state: 2 };
  function clean(kind, v) {
    var s = String(v == null ? "" : v);
    try { s = s.normalize("NFC"); } catch (x) { /* old browser */ }
    s = s.replace(INVISIBLE, "").replace(ALLOW[kind], "");
    if (kind !== "email" && kind !== "zip" && kind !== "state") s = s.replace(/\s{2,}/g, " ");
    return s.slice(0, MAXLEN[kind]);
  }
  var RULES = {
    name:   function (v) { return /^[\p{L}\p{M}][\p{L}\p{M} .'\-]*[\p{L}\p{M}.]$/u.test(v) && v.trim().split(/\s+/).length >= 2; },
    city:   function (v) { return /^[\p{L}\p{M}][\p{L}\p{M} .'\-]{1,49}$/u.test(v); },
    street: function (v) { return v.length >= 4 && /\d/.test(v) && /\p{L}/u.test(v); },
    apt:    function (v) { return true; },
    email:  function (v) { return !v || /^[^\s@]{1,64}@[A-Za-z0-9](?:[A-Za-z0-9\-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9\-]{0,61}[A-Za-z0-9])?)+$/.test(v); },
    state:  function (v) { return US_STATES.indexOf(v.toUpperCase()) >= 0; }
  };
  // US phone (NANP): 10 digits, area code and exchange can't start with 0/1
  function phoneDigits(v) {
    var d = String(v).replace(/\D/g, "");
    if (d.charAt(0) === "1") d = d.slice(1); // +1 country code (no US area code starts with 1)
    return d.slice(0, 10);
  }
  function phoneValid(v) { return /^[2-9]\d{2}[2-9]\d{6}$/.test(phoneDigits(v)) && !/^(\d)\1{9}$/.test(phoneDigits(v)); }
  function phoneFormat(d) {
    if (d.length < 4) return d;
    if (d.length < 7) return "(" + d.slice(0, 3) + ") " + d.slice(3);
    return "(" + d.slice(0, 3) + ") " + d.slice(3, 6) + "-" + d.slice(6, 10);
  }

  var F = {};
  var zipState = { zip: "", ok: false, verified: false, places: [], ctrl: null, timer: null };
  var zipCache = {};

  function setMsg(id, text, kind) {
    var m = $("#" + id); if (!m) return;
    m.textContent = text || "";
    m.className = "field__msg" + (kind ? " is-" + kind : "");
  }
  function markField(el, ok) {
    el.classList.toggle("invalid", ok === false);
    el.classList.toggle("valid", ok === true);
    el.setAttribute("aria-invalid", ok === false ? "true" : "false");
  }
  function setZipIcon(kind) { $("#zipIcon").className = "zip__icon" + (kind ? " is-" + kind : ""); }

  function lockAddress(lock) {
    $("#addrGroup").disabled = lock;
    updateSendButtons();
  }
  function fillPlaces(places, state) {
    var list = $("#cityList"); list.textContent = "";
    places.forEach(function (p) { var o = document.createElement("option"); o.value = p; list.appendChild(o); });
    F.city.value = places[0] || "";
    F.state.value = state || "";
    F.state.readOnly = !!state;
    markField(F.city, places.length ? true : null);
    markField(F.state, state ? true : null);
  }

  function zipReset(msg) {
    if (zipState.ctrl) { try { zipState.ctrl.abort(); } catch (x) { /* ignore */ } }
    clearTimeout(zipState.timer);
    zipState.ok = false; zipState.verified = false; zipState.places = []; zipState.zip = "";
    setZipIcon(""); markField(F.zip, null);
    $("#sendStatus").hidden = true;
    fillPlaces([], ""); F.state.readOnly = true;
    setMsg("zipStatus", msg || "Enter your 5-digit US ZIP code to unlock the address fields.");
    lockAddress(true);
  }
  function zipAccept(zip5, data, verified) {
    zipState.ok = true; zipState.verified = verified; zipState.zip = zip5;
    setZipIcon(verified ? "ok" : "warn"); markField(F.zip, true);
    if (verified) {
      var places = [], st = "";
      (data.places || []).forEach(function (p) {
        var n = clean("city", p["place name"]); if (n && places.indexOf(n) < 0) places.push(n);
        st = st || clean("state", p["state abbreviation"]).toUpperCase();
      });
      zipState.places = places;
      fillPlaces(places, st);
      var label = places[0] + ", " + st + (places.length > 1 ? " (+" + (places.length - 1) + " more — pick yours in City)" : "");
      setMsg("zipStatus", "✓ " + label, "ok");
    } else {
      fillPlaces([], "");
      F.state.readOnly = false;
      setMsg("zipStatus", "We couldn't reach the ZIP lookup service. Please type your city and state — our team will confirm your address.", "warn");
    }
    lockAddress(false);
  }
  function zipLookup() {
    var raw = F.zip.value, m = /^(\d{5})(?:-?(\d{4}))?$/.exec(raw);
    if (!m) {
      zipReset();
      if (raw.replace(/\D/g, "").length >= 5) { markField(F.zip, false); setZipIcon("err"); setMsg("zipStatus", "Use a 5-digit ZIP code (e.g. 75201) or ZIP+4 (75201-1234).", "err"); }
      return;
    }
    var zip5 = m[1];
    if (zipState.ok && zipState.zip === zip5) return;
    zipReset("Checking ZIP code…"); setZipIcon("loading");
    if (zipCache[zip5]) { var c = zipCache[zip5]; return c === 404 ? zipNotFound() : zipAccept(zip5, c, true); }

    var ctrl = typeof AbortController === "function" ? new AbortController() : null;
    zipState.ctrl = ctrl;
    var timeout = setTimeout(function () { if (ctrl) ctrl.abort(); }, 8000);
    fetch(ZIP_API + zip5, { method: "GET", mode: "cors", credentials: "omit", referrerPolicy: "no-referrer", cache: "force-cache", signal: ctrl ? ctrl.signal : undefined })
      .then(function (r) {
        if (r.status === 404) return 404;
        if (!r.ok) throw new Error("HTTP " + r.status);
        return r.json();
      })
      .then(function (data) {
        clearTimeout(timeout);
        if (zipState.ctrl !== ctrl) return; // a newer lookup is running
        if (data === 404 || !data || !Array.isArray(data.places) || !data.places.length) { zipCache[zip5] = 404; return zipNotFound(); }
        zipCache[zip5] = data; zipAccept(zip5, data, true);
      })
      .catch(function () {
        clearTimeout(timeout);
        if (zipState.ctrl !== ctrl) return;
        if (ZIP_ALLOW_UNVERIFIED_WHEN_OFFLINE) zipAccept(zip5, null, false);
        else { setZipIcon("err"); setMsg("zipStatus", "We couldn't verify your ZIP code right now. Please check your connection and try again.", "err"); }
      });
  }
  function zipNotFound() {
    zipState.ok = false; setZipIcon("err"); markField(F.zip, false);
    setMsg("zipStatus", "This ZIP code was not found in the United States. Please check it and try again.", "err");
    lockAddress(true);
  }

  function readForm() {
    // every value goes through the character filter again here, so a value
    // that never passed through typing (script, extension) is cleaned too
    function val(k) { return clean(k, F[k].value).trim(); }
    return {
      name: val("name"), phone: phoneDigits(clean("phone", F.phone.value)), zip: val("zip"),
      city: val("city"), state: val("state").toUpperCase(),
      street: val("street"), apt: val("apt"), email: val("email")
    };
  }
  function validateAll(show) {
    var v = readForm(), bad = [];
    function check(el, ok, msgId, msg) {
      if (show) { markField(el, ok); if (msgId) setMsg(msgId, ok ? "" : msg, ok ? "" : "err"); }
      if (!ok) bad.push(el);
    }
    check(F.name, RULES.name(v.name), "fNameMsg", "Please enter your first and last name (letters only).");
    check(F.phone, phoneValid(v.phone), "fPhoneMsg", "Please enter a valid 10-digit US phone number.");
    if (!zipState.ok) { bad.push(F.zip); if (show) { markField(F.zip, false); if (!/^✓/.test($("#zipStatus").textContent)) setMsg("zipStatus", $("#zipStatus").textContent || "Please enter a valid US ZIP code.", "err"); } }
    else {
      var cityOk = RULES.city(v.city) && (!zipState.verified || zipState.places.some(function (p) { return p.toLowerCase() === v.city.toLowerCase(); }));
      check(F.city, cityOk, null);
      check(F.state, RULES.state(v.state), null);
      check(F.street, RULES.street(v.street), "fStreetMsg", "Please enter the street number and name.");
      check(F.email, RULES.email(v.email), "fEmailMsg", "Please check your email address.");
    }
    return { v: v, bad: bad };
  }
  function updateSendButtons() {
    var ready = zipState.ok && cart.length > 0;
    $$("#sendButtons .send__btn").forEach(function (b) { b.disabled = !ready; });
  }

  /* ---------- payment method + bacteriostatic water reminder ---------- */
  function paymentChoice() {
    var r = document.querySelector('#payGroup input[name="payment"]:checked');
    return r && (r.value === "Zelle" || r.value === "Venmo") ? r.value : "";
  }
  function isWater(p) { return !!p && /bacteriostatic/i.test(p.id + " " + p.name); }
  function cartHasWater() { return cart.some(function (it) { return isWater(BY_ID[it.id]); }); }
  // first Bacteriostatic Water size that can be added right now (null when none is in stock)
  function waterOffer() {
    for (var i = 0; i < PRODUCTS.length; i++) {
      if (!isWater(PRODUCTS[i])) continue;
      for (var j = 0; j < PRODUCTS[i].variants.length; j++) {
        if (PRODUCTS[i].variants[j].status === "available") return { p: PRODUCTS[i], v: PRODUCTS[i].variants[j], idx: j };
      }
    }
    return null;
  }
  // one Bacteriostatic Water per vial already in the cart (change the ratio here if needed)
  var WATER_PER_VIAL = 1;
  function waterQtyNeeded() {
    var vials = cart.reduce(function (s, it) { return s + (isWater(BY_ID[it.id]) ? 0 : it.qty); }, 0);
    return Math.max(1, Math.min(99, Math.ceil(vials * WATER_PER_VIAL)));
  }
  var pendingChannel = null, waterFocus = null;
  function openWaterNotice(channel) {
    pendingChannel = channel; waterFocus = document.activeElement;
    var offer = waterOffer(), add = $("#waterAdd");
    add.hidden = !offer;
    if (offer) { var n = waterQtyNeeded(); add.textContent = "Add " + n + " × Bacteriostatic Water — " + fmt(offer.v.price * n); }
    $("#waterNotice").hidden = false;
    (offer ? add : $("#waterSkip")).focus({ preventScroll: true });
  }
  function closeWaterNotice() {
    $("#waterNotice").hidden = true; pendingChannel = null;
    if (waterFocus && waterFocus.focus) waterFocus.focus({ preventScroll: true });
  }

  function buildMessage(v) {
    var lines = cart.map(function (it) {
      var p = BY_ID[it.id], vv = findVariant(it);
      return "• " + it.qty + "x " + p.name + " " + vv.size + " — " + fmt(vv.price * it.qty);
    });
    var addr = v.street + (v.apt ? ", " + v.apt : "") + "\n" + v.city + ", " + v.state + " " + v.zip;
    return "Hello Nexus Peptides! I'd like to request a research order:\n\n" + lines.join("\n") +
      "\n\nSubtotal: " + fmt(cartTotal()) + " (USD)" +
      "\nPayment method: " + paymentChoice() +
      "\n\nName: " + v.name +
      "\nPhone: " + phoneFormat(v.phone) +
      (v.email ? "\nEmail: " + v.email : "") +
      "\nShipping address:\n" + addr +
      (zipState.verified ? "" : "\n(ZIP not verified)") +
      "\n\nI confirm these products are for laboratory research use only.";
  }
  function copyText(text) {
    var ok = false;
    try {
      var ta = document.createElement("textarea");
      ta.value = text; ta.setAttribute("readonly", ""); ta.style.position = "fixed"; ta.style.opacity = "0"; ta.style.top = "0";
      document.body.appendChild(ta); ta.select(); ta.setSelectionRange(0, text.length);
      ok = document.execCommand("copy"); document.body.removeChild(ta);
    } catch (x) { ok = false; }
    if (navigator.clipboard && window.isSecureContext) { navigator.clipboard.writeText(text).catch(function () { /* already tried */ }); ok = true; }
    return ok;
  }
  function openExternal(url, sameTab) {
    if (sameTab) { window.location.href = url; return; }
    var w = window.open(url, "_blank");
    if (w) { try { w.opener = null; } catch (x) { /* ignore */ } } else window.location.href = url;
  }
  function showSendStatus(text, withCopy, msg) {
    var box = $("#sendStatus"); box.textContent = ""; box.hidden = false;
    var p = document.createElement("span"); p.textContent = text; box.appendChild(p);
    if (withCopy) {
      var b = document.createElement("button"); b.type = "button"; b.className = "link"; b.textContent = "Copy order again";
      b.addEventListener("click", function () { copyText(msg); b.textContent = "Copied ✓"; });
      box.appendChild(b);
    }
  }

  function sendOrder(channel, skipWaterNotice) {
    var err = $("#formError"); err.textContent = ""; $("#sendStatus").hidden = true;
    if (!cart.length) return;
    var res = validateAll(true);
    if (res.bad.length) {
      err.textContent = "Please review the highlighted fields.";
      if (!res.bad[0].disabled) res.bad[0].focus();
      return;
    }
    if (!$("#fRuo").checked) { err.textContent = "Please confirm the research-use statement to continue."; $("#fRuo").focus(); return; }
    if (!paymentChoice()) {
      err.textContent = "Please choose a payment method: Zelle or Venmo.";
      $("#payGroup").classList.add("invalid");
      $('#payGroup input[name="payment"]').focus();
      return;
    }
    // every other product is lyophilized and needs Bacteriostatic Water for reconstitution
    if (!skipWaterNotice && !cartHasWater()) { openWaterNotice(channel); return; }
    var msg = buildMessage(res.v);

    if (channel === "whatsapp" && CFG.whatsapp) {
      openExternal("https://wa.me/" + encodeURIComponent(CFG.whatsapp) + "?text=" + encodeURIComponent(msg));
      showSendStatus("WhatsApp opened with your order — just tap send.");
    } else if (channel === "sms" && CFG.sms) {
      // "?&body=" is understood by both iOS and Android
      openExternal("sms:" + CFG.sms + "?&body=" + encodeURIComponent(msg), true);
      showSendStatus("Your Messages app should open with the order ready to send. On a computer, use WhatsApp or Telegram instead.");
    } else if (channel === "telegram" && CFG.telegram) {
      var copied = copyText(msg);
      openExternal("https://t.me/" + encodeURIComponent(CFG.telegram).replace(/^%2B/, "+"));
      showSendStatus(copied ? "Order copied! In the Telegram chat, paste it (long-press → Paste) and send." :
        "Telegram opened. Tap “Copy order again”, then paste it in the chat and send.", true, msg);
    }
  }

  function initCheckout() {
    ["name", "phone", "zip", "city", "state", "street", "apt", "email"].forEach(function (k) {
      F[k] = $("#f" + k.charAt(0).toUpperCase() + k.slice(1));
    });
    // filter every keystroke / paste / autofill
    Object.keys(F).forEach(function (k) {
      F[k].addEventListener("input", function () {
        var el = F[k], before = el.value, after = clean(k, before);
        if (k === "phone") after = phoneFormat(phoneDigits(after));
        if (k === "state") after = after.toUpperCase();
        if (after !== before) {
          var pos = el.selectionStart, diff = before.length - after.length;
          el.value = after;
          try { if (pos != null && k !== "phone") el.setSelectionRange(Math.max(0, pos - diff), Math.max(0, pos - diff)); } catch (x) { /* type=email */ }
        }
        if (k !== "zip") { el.classList.remove("invalid"); var mid = "f" + k.charAt(0).toUpperCase() + k.slice(1) + "Msg"; if ($("#" + mid)) setMsg(mid, ""); }
        $("#formError").textContent = "";
      });
    });
    F.zip.addEventListener("input", function () {
      clearTimeout(zipState.timer);
      var digits = F.zip.value.replace(/\D/g, "");
      if (digits.length < 5) { if (zipState.ok || zipState.ctrl) zipReset(); return; }
      zipState.timer = setTimeout(zipLookup, 350);
    });
    F.zip.addEventListener("change", function () { clearTimeout(zipState.timer); if (F.zip.value) zipLookup(); }); // browser autofill
    F.zip.addEventListener("blur", function () { clearTimeout(zipState.timer); if (F.zip.value) zipLookup(); });
    F.zip.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); zipLookup(); } });
    // blur checks for friendly, early feedback
    F.name.addEventListener("blur", function () { if (F.name.value) { var ok = RULES.name(F.name.value.trim()); markField(F.name, ok); setMsg("fNameMsg", ok ? "" : "Please enter your first and last name (letters only).", ok ? "" : "err"); } });
    F.phone.addEventListener("blur", function () { if (F.phone.value) { var ok = phoneValid(F.phone.value); markField(F.phone, ok); setMsg("fPhoneMsg", ok ? "" : "Please enter a valid 10-digit US phone number.", ok ? "" : "err"); } });
    F.email.addEventListener("blur", function () { var ok = RULES.email(F.email.value.trim()); markField(F.email, F.email.value ? ok : null); setMsg("fEmailMsg", ok ? "" : "Please check your email address.", ok ? "" : "err"); });

    $("#orderForm").addEventListener("submit", function (e) { e.preventDefault(); });
    var channels = { whatsapp: CFG.whatsapp, sms: CFG.sms, telegram: CFG.telegram };
    $$("#sendButtons .send__btn").forEach(function (b) {
      var ch = b.getAttribute("data-channel");
      b.hidden = !channels[ch];
      b.addEventListener("click", function () { sendOrder(ch); });
    });
    $$('#payGroup input[name="payment"]').forEach(function (r) {
      r.addEventListener("change", function () { $("#payGroup").classList.remove("invalid"); $("#formError").textContent = ""; });
    });
    $("#waterAdd").addEventListener("click", function () {
      var offer = waterOffer(); closeWaterNotice();
      if (offer) { addToCart(offer.p.id, offer.idx, waterQtyNeeded()); $("#cartItems").scrollIntoView({ block: "start" }); }
    });
    $("#waterSkip").addEventListener("click", function () {
      var ch = pendingChannel; closeWaterNotice();
      if (ch) sendOrder(ch, true);
    });
    if (!CFG.whatsapp && !CFG.sms && !CFG.telegram) $("#formError").textContent = "Ordering is not configured yet. Please contact us by phone.";
    zipReset();
  }

  /* ---------- events ---------- */
  function onGridClick(e) {
    var card = e.target.closest(".card"); if (!card) return;
    var id = card.getAttribute("data-id"), p = BY_ID[id];
    var sz = e.target.closest("[data-size]");
    if (sz) { selected[id] = +sz.getAttribute("data-size"); $$('.card[data-id="' + id + '"]').forEach(refreshCard); return; }
    if (e.target.closest("[data-add]")) { addToCart(id, sel(p), 1); return; }
    if (e.target.closest("[data-open]")) openModal(id);
  }

  function bind() {
    $("#catalogGrid").addEventListener("click", onGridClick);
    $("#featuredGrid").addEventListener("click", onGridClick);

    $("#catChips").addEventListener("click", function (e) {
      var c = e.target.closest("[data-cat]"); if (!c) return; state.cat = c.getAttribute("data-cat"); renderCatalog();
    });
    $("#catTiles").addEventListener("click", function (e) {
      var c = e.target.closest("[data-cat]"); if (!c) return; state.cat = c.getAttribute("data-cat"); renderCatalog();
      $("#catalog").scrollIntoView({ behavior: "smooth" });
    });
    var deb;
    $("#searchInput").addEventListener("input", function (e) {
      clearTimeout(deb); var v = e.target.value; deb = setTimeout(function () { state.q = v; renderCatalog(); }, 120);
    });
    $("#onlyAvailable").addEventListener("change", function (e) { state.onlyAv = e.target.checked; renderCatalog(); });
    $("#sortSelect").addEventListener("change", function (e) { state.sort = e.target.value; renderCatalog(); });
    $("#clearFilters").addEventListener("click", function () {
      state = { q: "", cat: "All", onlyAv: false, sort: state.sort };
      $("#searchInput").value = ""; $("#onlyAvailable").checked = false; renderCatalog();
    });
    $("#searchOpen").addEventListener("click", function () {
      $("#catalog").scrollIntoView({ behavior: "smooth" });
      setTimeout(function () { $("#searchInput").focus({ preventScroll: true }); }, 450);
    });

    // modal
    $("#pmSizes").addEventListener("click", function (e) {
      var b = e.target.closest("[data-size]"); if (!b) return;
      selected[modalState.id] = +b.getAttribute("data-size"); renderModal();
      $$('.card[data-id="' + modalState.id + '"]').forEach(refreshCard);
    });
    $("#pmQty").addEventListener("click", function (e) {
      var b = e.target.closest("[data-q]"); if (!b) return;
      modalState.qty = Math.max(1, Math.min(99, modalState.qty + (+b.getAttribute("data-q")))); renderModal();
    });
    $("#pmAdd").addEventListener("click", function () {
      var p = BY_ID[modalState.id]; addToCart(p.id, sel(p), modalState.qty); closeLayer($("#productModal"));
    });

    // cart
    $("#cartOpen").addEventListener("click", function () { renderCart(); openLayer($("#cartDrawer")); });
    $("#cartBar").addEventListener("click", function () { renderCart(); openLayer($("#cartDrawer")); });
    $("#cartItems").addEventListener("click", function (e) {
      var row = e.target.closest(".ci"); if (!row) return;
      var i = +row.getAttribute("data-i");
      var q = e.target.closest("[data-cq]");
      if (q) { cart[i].qty = Math.max(0, Math.min(99, cart[i].qty + (+q.getAttribute("data-cq")))); if (!cart[i].qty) cart.splice(i, 1); saveCart(); }
      else if (e.target.closest("[data-rm]")) { cart.splice(i, 1); saveCart(); }
    });
    initCheckout();

    // close layers
    $$("[data-close]").forEach(function (b) {
      b.addEventListener("click", function () { closeLayer(b.closest(".modal, .drawer")); });
    });
    document.addEventListener("keydown", function (e) {
      if (e.key !== "Escape") return;
      if (!$("#waterNotice").hidden) { closeWaterNotice(); return; }
      if (!$("#productModal").hidden) closeLayer($("#productModal"));
      else if (!$("#cartDrawer").hidden) closeLayer($("#cartDrawer"));
    });

    // mobile menu
    var nav = $("#nav"), mb = $("#menuBtn");
    mb.addEventListener("click", function () { var o = nav.classList.toggle("open"); mb.setAttribute("aria-expanded", String(o)); });
    nav.addEventListener("click", function (e) { if (e.target.closest("a")) { nav.classList.remove("open"); mb.setAttribute("aria-expanded", "false"); } });

    // gate
    if (!store.get("nexus_ruo_ok", false)) {
      openLayer($("#gate"));
      $("#gateYes").addEventListener("click", function () { store.set("nexus_ruo_ok", true); closeLayer($("#gate")); });
    }
  }

  /* ---------- init ---------- */
  if (!PRODUCTS.length) {
    document.addEventListener("DOMContentLoaded", function () {
      var g = $("#catalogGrid"); if (g) g.innerHTML = '<p class="empty">Catalog unavailable. Run atualizar_site.py to generate data/catalogo.js.</p>';
    });
  }
  function init() {
    renderStatic(); renderChips(); renderFeatured(); renderCatalog(); renderCart(); bind();
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init); else init();
})();
