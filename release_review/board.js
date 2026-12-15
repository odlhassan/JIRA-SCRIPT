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
  $("film").querySelector("small").textContent = hero?.title || hero?.brief || "";
  const sequence = stories;
  function elem(tag, cls, text) {
    const node = document.createElement(tag);
    node.className = cls;
    if (text) node.textContent = text;
    return node;
  }
  function card(item, highlight) {
    const c = choices.find((x) => x[0] === item.product),
      row = elem(item.video_url ? "button" : "div", "row"),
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
    } else {
      icon.style.color = c[3];
      icon.style.background = c[4];
      icon.innerHTML =
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true"><path d="' +
        c[5] +
        '"/></svg>';
    }
    const copy = elem("div", "");
    copy.append(
      elem("small", "", item.product),
      elem("strong", "", highlight ? item.headline : item.title),
    );
    if (!highlight) copy.append(elem("p", "", item.brief));
    row.append(icon, copy);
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
  if (!stories.length)
    $("highlights").textContent = meetingRows.length
      ? "View meeting features to read the briefs."
      : "No published features yet.";
  stories.forEach((x) => $("highlights").append(card(x, true)));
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
      label = elem("span", "flex"),
      values = elem("span", "counts");
    values.append(
      elem("b", "current-count", String(current)),
      elem("span", "separator", "+"),
      elem("b", "earlier-count", String(earlier)),
    );
    label.append(elem("span", "", product), values);
    const track = elem("i", "track");
    for (const [className, count] of [
      ["current", current],
      ["earlier", earlier],
    ]) {
      const segment = elem("u", className);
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
        " earlier. View meeting features.",
    );
    bar.append(label, track);
    bar.onclick = () => {
      showCatalog(current ? currentDate : "", product);
    };
    $("bars").append(bar);
    $("product").add(new Option(product, product));
  });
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
  $("see").onclick = () => showCatalog(currentDate);
  $("reset").onclick = () =>
    showCatalog($("history-summary").hidden ? currentDate : "");
  $("home").onclick = () => {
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
    $("copy").onclick = async () => {
      const link = new URL(
        item.id ? "/release-review/watch/" + item.id : item.video_url,
        location.origin,
      ).href;
      try {
        await navigator.clipboard.writeText(link);
        $("copy").textContent = "Link copied";
      } catch {
        $("manual").value = link;
        $("manual").hidden = false;
        $("manual").select();
      }
    };
    if (!modal.open) modal.showModal();
    video.src = $("direct").href = originURL + item.video_url;
    video.play().catch(() => {});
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
    video.pause();
    video.removeAttribute("src");
    video.load();
  };
  const canvas = document.querySelector("canvas");
  function paint() {
    const width = canvas.clientWidth,
      height = canvas.clientHeight;
    if (!width) return;
    const ctx = canvas.getContext("2d"),
      mobile = width < 700;
    canvas.width = width * 2;
    canvas.height = height * 2;
    ctx.scale(2, 2);
    const bg = ctx.createRadialGradient(
      width * 0.8,
      height * 0.47,
      0,
      width * 0.8,
      height * 0.47,
      width * 0.62,
    );
    bg.addColorStop(0, "#075792");
    bg.addColorStop(0.65, "#072c57");
    bg.addColorStop(1, "#081d39");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, width, height);
    ctx.lineWidth = 0.88;
    for (let layer = 0; layer < 2; layer++) {
      for (let k = 0; k < 83; k++) {
        const t = k / 82;
        ctx.beginPath();
        for (let j = 0; j <= 320; j++) {
          const x = j / 320,
            y =
              layer === 0
                ? 0.54 +
                  0.41 * Math.sin(x * 8.2 - 1.2 + t * 1.1) +
                  t * 0.54 -
                  0.35 * x
                : 0.69 +
                  0.23 * Math.cos(x * 7.7 + 2.6 - t * 1.8) +
                  0.43 * t -
                  0.31 * x;
          const xx =
              width * ((mobile ? 0.05 : 0.355) + x * (mobile ? 0.95 : 0.645)),
            yy = height * (mobile ? 0.58 + y * 0.48 : y);
          if (!j) ctx.moveTo(xx, yy);
          else ctx.lineTo(xx, yy);
        }
        const grad = ctx.createLinearGradient(
          width * (mobile ? 0.05 : 0.355),
          0,
          width,
          0,
        );
        grad.addColorStop(0, "transparent");
        grad.addColorStop(0.38, layer ? "#329dff69" : "#2981ef65");
        grad.addColorStop(0.75, layer ? "#5cf7e3b0" : "#328bea88");
        grad.addColorStop(1, layer ? "#79ffdece" : "#58c7ffbb");
        ctx.strokeStyle = grad;
        ctx.stroke();
      }
    }
  }
  new ResizeObserver(paint).observe(canvas);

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
