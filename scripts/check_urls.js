const fs = require("fs");

async function checkOne(item) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 12000);
  try {
    const res = await fetch(item.url, {
      redirect: "follow",
      signal: controller.signal,
      headers: {
        "User-Agent":
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        Accept: "text/html,application/xhtml+xml",
      },
    });
    const text = await res.text();
    const titleMatch = text.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
    const title = titleMatch
      ? titleMatch[1].replace(/\s+/g, " ").trim().slice(0, 140)
      : "";
    const lower = text.toLowerCase();
    const keywords = [
      "expired",
      "no longer accepting",
      "job is closed",
      "position is closed",
      "position has been filled",
      "not found",
      "404",
      "apply now",
      "apply on company",
      "captcha",
      "cloudflare",
      "verify you are human",
      "job-closed",
      "this job is no longer available",
      "job you are looking for is no longer",
      "no longer available",
      "not available anymore",
      "taken down",
      "currently, there are no open positions",
      "no open positions available",
      "past_job",
    ];
    const indicators = keywords.filter(
      (kw) => lower.includes(kw) || res.url.toLowerCase().includes(kw)
    );
    const cleaned = text
      .replace(/<script[\s\S]*?<\/script>/gi, " ")
      .replace(/<style[\s\S]*?<\/style>/gi, " ")
      .replace(/<[^>]+>/g, " ")
      .replace(/\s+/g, " ")
      .trim();
    const snippet = cleaned.slice(0, 2000);
    const tailSnippet = cleaned.length > 2000 ? cleaned.slice(-800) : "";
    return {
      ...item,
      status: res.status,
      finalUrl: res.url,
      title,
      indicators,
      textLength: cleaned.length,
      snippet,
      ...(tailSnippet ? { tailSnippet } : {}),
    };
  } catch (err) {
    return { ...item, error: String(err) };
  } finally {
    clearTimeout(timer);
  }
}

(async () => {
  const args = process.argv.slice(2);
  if (args.length === 0) {
    console.error("Usage: node check_urls.js <urls.json | url1 url2 ...>");
    process.exit(1);
  }
  let items = [];
  if (args.length === 1 && fs.existsSync(args[0])) {
    items = JSON.parse(fs.readFileSync(args[0], "utf8"));
  } else {
    items = args.map((url, idx) => ({ index: idx + 1, url }));
  }
  const results = await Promise.all(items.map(checkOne));
  console.log(JSON.stringify(results, null, 2));
})();
