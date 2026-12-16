async function loadBriefing() {
  const response = await fetch("/api/release-review/showcase");
  if (!response.ok) throw new Error("Inventory unavailable");
  const data = await response.json();
  const originURL = location.origin;
  const $ = (id) => document.getElementById(id),
    rows = data.features;
  const productLogos = {
    "Digital Log": "logo-digital-log.png",
    "Fintech Fuel": "logo-fintech-fuel.png",
    OmniChat: "logo-omnichat.png",
    OmniConnect: "logo-omniconnect.png",
  };
  const choices = [
    [
      "OmniConnect",
      "Auxiliary Load Advisor",
      "Find which equipment drives energy use",
      "#006fc3",
      "#e8f3ff",
      "M3 20V4M3 20h19M6 15l5-6 4 3 6-8M16 4h5v5",
    ],
    [
      "Fintech Fuel",
      "Digital Twin: Replay",
      "Replay a fuel station incident step by step",
      "#087e74",
      "#def6ee",
      "M3 12a9 9 0 1 0 3-7L3 8m0-5v5h5M12 7v5l4 2",
    ],
    [
      "Digital Log",
      "Task Management Web",
      "Turn inspection findings into assigned tasks",
      "#864ec5",
      "#f2eafe",
      "M8 5H5v16h14V5h-3M9 3h6v4H9zM8 13l3 3 5-6",
    ],
    [
      "OmniChat",
      "Interactive Plots",
      "Explore sales trends in a chat response",
      "#bd601a",
      "#fff1e0",
      "M4 4h16v13H9l-5 4zM8 13v-2m4 2V8m4 5V6",
    ],
    [
      "OmniDocs",
      "Faster Document Processing",
      "Make new documents searchable sooner",
      "#186ab9",
      "#e9f3fe",
      "M5 3h10l4 4v4M5 3v18h6M8 8h5m-5 4h3M19 19l3 3M20 16a4 4 0 1 1-8 0 4 4 0 1 1 8 0",
    ],
    [
      "OmniProcess",
      "",
      "",
      "#456972",
      "#e6f1f2",
      "M4 18V8h5v10M9 18V4h6v14M15 18v-7h5v7M3 20h18",
    ],
  ];

  $("manage-review").hidden = !data.can_manage;
  const recordedDates = [
    ...new Set(rows.map((row) => row.ipp_meeting_date).filter(Boolean)),
  ]
    .sort()
    .reverse();
  const currentDate = recordedDates[0] || "older";
  const formatDate = (day) =>
    day === "older"
      ? "Older IPP meetings"
      : new Intl.DateTimeFormat("en-GB", {
          day: "numeric",
          month: "long",
          year: "numeric",
          timeZone: "UTC",
        }).format(new Date(day + "T00:00:00Z"));
  const recordedOn = (row, day) => (row.ipp_meeting_date || "older") === day;
  const meetingGroups = [...recordedDates, "older"]
    .map((key) => ({
      key,
      title:
        key === "older" ? formatDate(key) : "IPP meeting · " + formatDate(key),
      features: rows.filter((row) => recordedOn(row, key)),
    }))
    .filter((group) => group.features.length);
  const meetingRows = meetingGroups[0]?.features || [];
  const heading = formatDate(currentDate);
  $("meeting-title").textContent = heading;
  const featured = [
    ["Interactive Dashboards in Chat", "Explore dashboards directly in chat"],
    ["Price Writeback V2", "Import fuel price changes in bulk"],
    ["Standalone Query IDE", "Write and test queries in one workspace"],
    [
      "LogChat Admin Dashboard",
      "Review LogChat activity and audit information",
    ],
    [
      "AVN Migration to Enhanced OmniDocs",
      "Move staff with their accounts and chat history",
    ],
  ];

  const stories = [];
  for (const [title, headline] of featured) {
    const match = meetingRows.find(
      (row) => row.title === title && row.video_url,
    );
    if (match) stories.push({ ...match, headline });
  }
  for (const row of meetingRows) {
    if (row.video_url && !stories.some((item) => item.product === row.product))
      stories.push({ ...row, headline: row.title });
  }
  $("present").hidden = !stories.length;
  $("history-film").hidden = !data.overview_url;
  const film = {
    product: "Octopus Digital",
    headline: "Period highlights",
    brief: "R&D achievements",
    video_url: data.overview_url,
  };
  const hero = data.overview_url ? film : stories[0];
  $("film").hidden = !hero;
  $("film-label").textContent = data.overview_url
    ? "Watch the highlights"
    : "Watch the first demo";
  const seconds = Math.round(data.overview_duration);
  const runtime =
    seconds > 0
      ? Math.floor(seconds / 60) + ":" + String(seconds % 60).padStart(2, "0")
      : "";
  $("film").querySelector("small").textContent = data.overview_url
    ? [film.brief, runtime].filter(Boolean).join(" · ")
    : hero?.title || "";
  const sequence = stories;
  function elem(tag, cls, text) {
    const node = document.createElement(tag);
    node.className = cls;
    if (text) node.textContent = text;
    return node;
  }
  function productIcon(item) {
    const c = choices.find((x) => x[0] === item.product),
      icon = elem("span", "icon");
    const logo = productLogos[item.product];
    if (logo) {
      icon.classList.add("has-logo");
      const img = document.createElement("img");
      img.src = "/release-review-assets/" + logo;
      img.alt = item.product + " logo";
      img.loading = "lazy";
      img.decoding = "async";
      icon.append(img);
    } else if (c) {
      icon.style.color = c[3];
      icon.style.background = c[4];
      icon.innerHTML =
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true"><path d="' +
        c[5] +
        '"/></svg>';
    }
    return icon;
  }
  function card(item, highlight, overview = false) {
    const row = elem(item.video_url ? "button" : "div", "row");
    const copy = elem("div", "info");
    copy.append(
      elem("small", "", item.product),
      elem("strong", "", highlight ? item.headline : item.title),
    );
    if (!highlight) copy.append(elem("p", "", item.brief));
    if (!overview) row.append(productIcon(item));
    row.append(copy);
    if (item.video_url) {
      row.append(elem("span", "mini"));
      row.onclick = () => openPlayer(item);
    }
    return row;
  }
  $("total").textContent = meetingRows.length;
  $("demos").textContent = meetingRows.filter((row) => row.video_url).length;
  $("products").textContent = new Set(
    meetingRows.map((row) => row.product),
  ).size;
  const numberFormat = new Intl.NumberFormat("en-GB");
  $("history-features").textContent = numberFormat.format(rows.length);
  $("history-demos").textContent = numberFormat.format(
    rows.filter((row) => row.video_url).length,
  );
  $("history-products").textContent = numberFormat.format(
    new Set(rows.map((row) => row.product)).size,
  );
  meetingGroups.forEach((group) =>
    $("meeting").add(new Option(group.title, group.key)),
  );
  let selected = "";
  function showMeeting(filter = "") {
    selected = filter;
    const highlights = !filter;
    const items = highlights
      ? stories
      : meetingRows.filter((row) => filter === "*" || row.product === filter);
    $("list-heading").textContent = highlights
      ? "Meeting highlights"
      : filter === "*"
        ? "All features"
        : filter;
    $("see").textContent = highlights
      ? "View all " + meetingRows.length + " →"
      : "← Highlights";
    $("see").hidden = !meetingRows.length;
    $("highlights").replaceChildren(
      ...items.map((item) => card(item, highlights, true)),
    );
    if (!items.length)
      $("highlights").textContent = meetingRows.length
        ? "View all features to read the briefs."
        : "No published features yet.";
    for (const bar of $("bars").children)
      bar.setAttribute("aria-pressed", String(bar.dataset.product === filter));
  }
  const counts = data.products
    .map((product) => {
      const current = meetingRows.filter(
        (row) => row.product === product,
      ).length;
      const total = rows.filter((row) => row.product === product).length;
      return { product, current, earlier: total - current, total };
    })
    .sort(
      (a, b) => b.current - a.current || a.product.localeCompare(b.product),
    );
  const largestTotal = Math.max(1, ...counts.map((row) => row.total));
  counts.forEach(({ product, current, earlier }) => {
    const bar = elem("button", "bar"),
      label = elem("span", "", product),
      values = elem("span", "values");
    values.append(
      elem("b", "current-count", String(current)),
      elem("em", "separator", "+"),
      elem("span", "earlier-count", String(earlier)),
    );
    const symbol = productIcon({ product });
    symbol.className = "symbol";
    symbol.setAttribute("aria-hidden", "true");
    bar.dataset.product = product;
    const track = elem("span", "stack");
    for (const [className, count] of [
      ["current", current],
      ["earlier", earlier],
    ]) {
      const segment = elem("i", className);
      segment.style.width = (count / largestTotal) * 100 + "%";
      track.append(segment);
    }
    bar.setAttribute(
      "aria-label",
      product +
        ", " +
        current +
        " this meeting, " +
        earlier +
        " earlier. " +
        (current ? "Filter meeting features." : "View history."),
    );
    bar.append(symbol, label, values, track);
    bar.onclick = () => {
      if (!current) return showCatalog("", product);
      showMeeting(selected === product ? "" : product);
      if (matchMedia("(max-width:640px)").matches)
        $("list-heading").scrollIntoView({ block: "nearest" });
    };
    $("bars").append(bar);
    $("product").add(new Option(product, product));
  });
  showMeeting();
  function render() {
    const day = $("meeting").value,
      base = day ? rows.filter((row) => recordedOn(row, day)) : rows;
    const hits = base.filter(
      (x) =>
        (!$("product").value || x.product === $("product").value) &&
        (!$("type").value ||
          Boolean(x.video_url) === ($("type").value === "With demo")) &&
        [x.product, x.title, x.brief]
          .join(" ")
          .toLowerCase()
          .includes($("search").value.toLowerCase().trim()),
    );
    const list = $("list");
    const inHistory = !$("history-summary").hidden;
    const activeFilters =
      day || $("product").value || $("type").value || $("search").value.trim();
    if (inHistory) {
      const matchingIds = new Set(hits.map((row) => row.id));
      const sections = meetingGroups.flatMap((group) => {
        const features = group.features.filter((row) =>
          matchingIds.has(row.id),
        );
        if (!features.length) return [];
        const section = elem("details", "panel history-group");
        section.dataset.meeting = group.key;
        section.open = group.key === currentDate || Boolean(activeFilters);
        const title = elem("summary", "", group.title);
        const videos = features.filter((row) => row.video_url).length;
        title.append(
          elem(
            "small",
            "",
            features.length + " features · " + videos + " demos",
          ),
        );
        section.append(title);
        if (group.key === "older") {
          section.append(
            elem(
              "p",
              "muted",
              "Archive recordings are grouped here until their IPP meeting dates are confirmed.",
            ),
          );
        }
        const items = elem("div", "list");
        items.append(...features.map((row) => card(row, false)));
        section.append(items);
        return [section];
      });
      list.className = "";
      list.replaceChildren(...sections);
    } else {
      list.className = "panel list";
      list.replaceChildren(...hits.map((row) => card(row, false)));
    }
    list.hidden = !hits.length;
    $("found").textContent = hits.length
      ? hits.length + " of " + base.length + " features"
      : "No matches. Try another search or clear filters.";
  }
  function showCatalog(day = "", product = "") {
    const history = day !== currentDate;
    $("overview").hidden = true;
    $("catalog").hidden = false;
    $("all").className = history ? "on" : "";
    $("home").className = history ? "" : "on";
    $("catalog-heading").textContent = history
      ? "History and all features"
      : heading + " · Meeting features";
    $("history-summary").hidden = !history;
    $("meeting").hidden = !history;
    $("meeting").value = day;
    $("product").value = product;
    $("search").value = $("type").value = "";
    render();
    window.scrollTo(0, 0);
  }
  $("all").onclick = () => showCatalog();
  $("see").onclick = () => showMeeting(selected ? "" : "*");
  $("reset").onclick = () =>
    showCatalog($("history-summary").hidden ? currentDate : "");
  $("home").onclick = () => {
    showMeeting();
    $("overview").hidden = false;
    $("catalog").hidden = true;
    $("all").className = "";
    $("home").className = "on";
    window.scrollTo(0, 0);
  };
  $("search").oninput =
    $("product").onchange =
    $("type").onchange =
    $("meeting").onchange =
      render;
  const modal = $("modal"),
    video = document.querySelector("video");
  let index = -1;
  let returnHash = "";
  function openPlayer(item, i = -1) {
    index = i;
    modal.className = i >= 0 ? "present" : "";
    $("label").textContent = item.product;
    $("caption").textContent = item.headline || item.title;
    $("detail").textContent = item.brief;
    $("error").hidden = true;
    $("foot").hidden = i < 0;
    $("step").textContent = i + 1 + " / " + sequence.length;
    $("prev").disabled = i === 0;
    $("next").textContent = i === sequence.length - 1 ? "Finish" : "Next →";
    $("manual").hidden = true;
    $("copy").textContent = "Copy video link";
    const hash = "#modal-" + (item.id || "highlights");
    if (!modal.open) returnHash = location.hash.startsWith("#modal-") ? "" : location.hash;
    history.replaceState(history.state, "", hash);
    $("copy-modal").textContent = "Copy modal link";
    $("copy-modal").onclick = () => copyLink($("copy-modal"), new URL("/release-review" + hash, originURL).href);
    const videoLink = new URL(item.id ? "/release-review/watch/" + item.id : item.video_url, originURL);
    $("copy").onclick = () => copyLink($("copy"), videoLink.href);
    if (!modal.open) modal.showModal();
    video.src = $("direct").href = originURL + item.video_url;
    video.play().catch(() => {});
  }
  async function copyLink(button, link) {
    try {
      await navigator.clipboard.writeText(link);
      button.textContent = "Link copied";
    } catch {
      $("manual").value = link;
      $("manual").hidden = false;
      $("manual").select();
    }
  }
  video.onerror = () => {
    if (modal.open && video.hasAttribute("src")) $("error").hidden = false;
  };
  $("film").onclick = () => openPlayer(hero);
  $("present").onclick = () => openPlayer(stories[0], 0);
  $("history-film").onclick = () => openPlayer(film);
  $("next").onclick = () =>
    index < sequence.length - 1
      ? openPlayer(sequence[index + 1], index + 1)
      : modal.close();
  $("prev").onclick = () => {
    if (index > 0) openPlayer(sequence[index - 1], index - 1);
  };
  $("close").onclick = () => modal.close();
  modal.onclose = () => {
    history.replaceState(history.state, "", location.pathname + location.search + returnHash);
    video.pause();
    video.removeAttribute("src");
    video.load();
  };
  setupWave(document.querySelector(".sea"), modal);

  function setupWave(canvas, modal) {
    const ctx = canvas.getContext("2d"),
      reduced = matchMedia("(prefers-reduced-motion: reduce)");
    let W,
      H,
      mobile,
      raf,
      last = 0,
      inView = true;
    function size() {
      W = canvas.clientWidth;
      H = canvas.clientHeight / 1.32;
      mobile = W <= 640;
      if (!W || !H) return;
      let px = Math.min(2, devicePixelRatio || 1);
      canvas.width = Math.round(px * W);
      canvas.height = Math.round(px * canvas.clientHeight);
      ctx.setTransform(px, 0, 0, px, 0, px * H * 0.16);
      paint(0);
    }
    // Interpolate between the crest and trough so each stroke follows the same wave.
    function paint(t) {
      if (!W || !H) return;
      ctx.clearRect(0, -H * 0.17, W, H * 1.34);
      const time = t * 0.00048,
        s = Math.sin;
      const steep = (x) => 1 / (1 + Math.exp(-16 * (x - 0.597)));
      const crest = (x) =>
        mobile
          ? 0.67 - 0.27 * x - 0.09 * s(4.8 * x - 1) + 0.018 * s(time + 6 * x)
          : 0.785 +
            0.053 * s(x * 7 - 0.6) -
            0.614 * steep(x) +
            0.069 * s(10 * x + 2.4) +
            0.028 * s(time + x * 8);
      const trough = (x) =>
        mobile
          ? 0.95 - 0.06 * s(6 * x + 0.5)
          : 0.93 +
            0.047 * s(x * 10 + 1.7) -
            0.122 * steep(x) +
            0.083 * s(11 * x - 1.8) +
            0.024 * s(7 * x - time);
      const band = (x, v) =>
        H *
        (crest(x) * (1 - v) +
          trough(x) * v +
          (0.03 * s(time + 8 * x + 5 * v) + 0.018 * s(17 * x - time - v * 8)) *
            s(v * Math.PI));
      let grad = ctx.createLinearGradient(0, H * 0.15, W, H * 0.67);
      for (const [k, c] of [
        [0, "#13bbcd00"],
        [0.16, "#53dbd946"],
        [0.36, "#0294c8b8"],
        [0.54, "#007dba"],
        [0.735, "#034a88"],
        [0.91, "#006caa"],
        [1, "#02abb8"],
      ])
        grad.addColorStop(k, c);
      function line(fn, rev = false) {
        let steps = 135;
        for (let i = 0; i <= steps; i++) {
          let x = (rev ? steps - i : i) / steps;
          ctx.lineTo(W * x, fn(x));
        }
      }
      function fill(a, b, color) {
        ctx.beginPath();
        line(a);
        line(b, true);
        ctx.closePath();
        ctx.fillStyle = color;
        ctx.fill();
      }
      fill(
        (x) => band(x, 0) - H * (0.06 + 0.055 * s(9 * x + time)),
        (x) => band(x, 0.62),
        "#199edd24",
      );
      fill(
        (x) => band(x, 0) - H * 0.055 * s(12 * x - 1.5 + time),
        (x) => band(x, 0.7),
        "#00bac947",
      );
      fill(
        (x) => band(x, 0),
        (x) => band(x, 1),
        grad,
      );
      let dark = ctx.createLinearGradient(W * 0.33, H * 0.5, W, H * 0.8);
      dark.addColorStop(0, "#056f9e00");
      dark.addColorStop(0.61, "#00385db0");
      dark.addColorStop(1, "#002e5b00");
      fill(
        (x) => band(x, 0.26 + 0.19 * s(8 * x - time)),
        (x) => band(x, 1),
        dark,
      );
      const m = ctx.createLinearGradient(0, 0, W, 0);
      [
        "#0d9cd600",
        "#027cc084",
        "#43f3edbb",
        "#81ffff66",
        "#73e5fd22",
        "#42f9e5bf",
      ].forEach((c, i) => m.addColorStop(i / 5, c));
      ctx.lineWidth = 0.82;
      ctx.strokeStyle = m;
      for (let j = 0; j < 64; j++) {
        const v = j / 63;
        ctx.beginPath();
        line(
          (x) =>
            band(x, 0.12 + v * 0.89) +
            H *
              (0.12 * s(x * 10 + 2 * v + time) -
                0.075 * s(x * 15 - time + v * 2)) *
              s(v * Math.PI + 0.7),
        );
        ctx.stroke();
      }
      ctx.lineWidth = 0.65;
      for (let j = 0; j < 34; j++) {
        const v = j / 33;
        ctx.beginPath();
        line(
          (x) =>
            band(x, 0.03 + 0.9 * v) +
            H * 0.136 * s(9 * x - 2.4 * v - time * 0.6 - 1.4),
        );
        ctx.strokeStyle = j % 5 ? "#5ddcf147" : "#84f9fc92";
        ctx.stroke();
      }
    }
    function tick(t) {
      if (
        !W ||
        !H ||
        !inView ||
        modal.open ||
        document.hidden ||
        reduced.matches
      )
        return;
      if (t - last > 45) {
        paint(t);
        last = t;
      }
      raf = requestAnimationFrame(tick);
    }

    function refreshWave() {
      cancelAnimationFrame(raf);
      size();
      tick(performance.now());
    }
    new ResizeObserver(refreshWave).observe(canvas);
    new IntersectionObserver(([entry]) => {
      inView = entry.isIntersecting;
      refreshWave();
    }).observe(canvas);
    reduced.addEventListener("change", refreshWave);
    document.addEventListener("visibilitychange", refreshWave);
    modal.addEventListener("close", refreshWave);
  }
  function openLinkedModal() {
    if (!location.hash.startsWith("#modal-")) return;
    const key = location.hash.slice(7);
    const item = key === "highlights" ? film : stories.find(row => row.id === key) || rows.find(row => row.id === key);
    if (item?.video_url) openPlayer(item);
  }
  window.addEventListener("hashchange", openLinkedModal);
  openLinkedModal();
  if (location.hash === "#history") {
    showCatalog();
  } else if (/^#feature-[a-f0-9]{32}$/.test(location.hash)) {
    const item = rows.find((row) => row.id === location.hash.slice(9));
    if (item) {
      showCatalog("", item.product);
      $("search").value = item.title;
      render();
    }
  }
}
loadBriefing().catch((error) => {
  console.error(error);
  document.querySelector("main").textContent =
    "The briefing could not load. Reload to try again.";
});
