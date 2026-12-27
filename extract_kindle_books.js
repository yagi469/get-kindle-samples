(() => {
  "use strict";

  const ORIGIN = location.origin;
  const AJAX_URL = `${ORIGIN}/hz/mycd/digital-console/ajax`;
  const BATCH_SIZE = 100;
  const MAX_PAGES = 200;
  const WAIT_MS = 300;
  const MAX_RETRIES = 3;

  // Sample を除く所有本・貸出本すべての originTypes
  const OWNED_ORIGIN_TYPES = [
    "Purchase",
    "KindleUnlimited",
    "Prime",
    "KOLL",
    "PublicLibraryLending",
    "PersonalLending",
    "ComicsUnlimited",
    "Comixology",
    "Rental",
    "FreeTrial",
    "DeviceRegistration",
    "Pottermore",
  ];

  function sleep(ms) {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  function findCsrfToken() {
    if (typeof window.csrfToken === "string" && window.csrfToken.trim()) {
      return window.csrfToken.trim();
    }
    if (
      window.mycdConfig &&
      typeof window.mycdConfig.csrfToken === "string" &&
      window.mycdConfig.csrfToken.trim()
    ) {
      return window.mycdConfig.csrfToken.trim();
    }
    const input = document.querySelector('input[name="csrfToken"]');
    if (input && typeof input.value === "string" && input.value.trim()) {
      return input.value.trim();
    }
    const scripts = document.querySelectorAll("script");
    const patterns = [
      /"csrfToken"\s*[:=]\s*"([^"]+)"/,
      /'csrfToken'\s*[:=]\s*'([^']+)'/,
      /var\s+csrfToken\s*=\s*"([^"]+)"/,
      /var\s+csrfToken\s*=\s*'([^']+)'/,
    ];
    for (const script of scripts) {
      const text = script.textContent || "";
      if (!text.includes("csrfToken")) continue;
      for (const pattern of patterns) {
        const match = text.match(pattern);
        if (match && match[1] && match[1].trim()) {
          return match[1].trim();
        }
      }
    }
    return null;
  }

  function findClientId() {
    if (
      window.mycdConfig &&
      typeof window.mycdConfig.clientId === "string" &&
      window.mycdConfig.clientId.trim()
    ) {
      return window.mycdConfig.clientId.trim();
    }
    return "MYCD_WebService";
  }

  async function callMycdApi(activity, activityInput, csrfToken, clientId) {
    const body = new URLSearchParams();
    body.append("activity", activity);
    body.append("clientId", clientId);
    body.append("csrfToken", csrfToken);
    body.append("activityInput", JSON.stringify(activityInput));

    let lastError = null;
    for (let attempt = 1; attempt <= MAX_RETRIES; attempt++) {
      try {
        const res = await fetch(AJAX_URL, {
          method: "POST",
          credentials: "include",
          headers: {
            "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
          },
          body: body.toString(),
        });

        if (res.status === 429 || res.status >= 500) {
          throw new Error(`HTTP ${res.status} ${res.statusText}`);
        }
        if (!res.ok) {
          throw new Error(`APIエラー: HTTP ${res.status} ${res.statusText}`);
        }
        return await res.json();
      } catch (err) {
        lastError = err;
        const retryable =
          err instanceof TypeError ||
          /HTTP (429|5\d\d)/.test(String(err && err.message));
        if (!retryable || attempt >= MAX_RETRIES) {
          break;
        }
        const delay = 500 * Math.pow(2, attempt - 1);
        console.warn(
          `[Kindle所有本抽出] ${activity} リトライ (${attempt}/${MAX_RETRIES}) ${delay}ms 待機... (${err.message})`
        );
        await sleep(delay);
      }
    }
    throw lastError || new Error(`${activity} の呼び出しに失敗しました。`);
  }

  async function fetchDevices(csrfToken, clientId) {
    try {
      console.log("[Kindle所有本抽出] 登録端末一覧を取得しています...");
      const data = await callMycdApi(
        "GetDevicesOverview",
        { surfaceType: "LargeDesktop" },
        csrfToken,
        clientId
      );
      const list = data?.GetDevicesOverview?.deviceList;
      if (Array.isArray(list)) {
        console.log(`[Kindle所有本抽出] 登録端末: ${list.length} 台`);
        return list;
      }
      console.warn(
        "[Kindle所有本抽出] 端末一覧の形式が想定外のため空配列で続行します。"
      );
      return [];
    } catch (err) {
      console.warn(
        `[Kindle所有本抽出] 端末一覧の取得に失敗したため空配列で続行します: ${err.message}`
      );
      return [];
    }
  }

  function buildOwnershipInput(contentType, startIndex, totalContentCount = -1) {
    return {
      showSharedContent: true,
      contentType,
      contentCategoryReference: "booksAll",
      itemStatusList: ["Active"],
      excludeExpiredItemsFor: [
        "KOLL",
        "Purchase",
        "Pottermore",
        "FreeTrial",
        "DeviceRegistration",
        "KindleUnlimited",
        "Sample",
        "Prime",
        "ComicsUnlimited",
        "Comixology",
      ],
      originTypes: OWNED_ORIGIN_TYPES,
      fetchCriteria: {
        sortOrder: "DESCENDING",
        sortIndex: "DATE",
        startIndex,
        batchSize: BATCH_SIZE,
        totalContentCount,
      },
      surfaceType: "LargeDesktop",
    };
  }

  async function fetchBooksForType(contentType, csrfToken, clientId) {
    const collected = [];
    const seenAsins = new Set();
    let startIndex = 0;
    let knownTotal = -1;
    let prevFirstAsin = null;
    let responseMeta = null;

    for (let page = 1; page <= MAX_PAGES; page++) {
      const totalLabel = knownTotal > 0 ? knownTotal : "?";
      console.log(
        `[Kindle所有本抽出] ${contentType} ページ ${page} を取得中 (startIndex=${startIndex}, 目標=${totalLabel})...`
      );
      const data = await callMycdApi(
        "GetContentOwnershipData",
        buildOwnershipInput(contentType, startIndex, knownTotal),
        csrfToken,
        clientId
      );

      const payload = data?.GetContentOwnershipData;
      const items = Array.isArray(payload?.items) ? payload.items : [];
      const explicitFailure = payload?.success === false || data?.success === false;

      if (page === 1 && payload && typeof payload === "object") {
        responseMeta = {};
        for (const [k, v] of Object.entries(payload)) {
          if (k === "items") continue;
          responseMeta[k] = v;
        }
        console.log("[Kindle所有本抽出] 1ページ目メタ情報:", responseMeta);
      }

      const pageTotal =
        typeof payload?.numberOfItems === "number" && payload.numberOfItems > 0
          ? payload.numberOfItems
          : typeof payload?.totalContentCount === "number" && payload.totalContentCount > 0
            ? payload.totalContentCount
            : typeof payload?.totalCount === "number" && payload.totalCount > 0
              ? payload.totalCount
              : -1;
      if (knownTotal <= 0 && pageTotal > 0) {
        knownTotal = pageTotal;
      }

      if (page === 1 && items.length === 0 && explicitFailure) {
        return { items: [], failed: true, responseMeta };
      }

      if (items.length === 0) {
        console.log("[Kindle所有本抽出] 空ページを受信したため終了します。");
        break;
      }

      const firstAsin = items[0]?.asin || null;
      if (firstAsin && firstAsin === prevFirstAsin) {
        console.log(
          `[Kindle所有本抽出] 前ページと同一の先頭ASIN (${firstAsin}) のため終了します。`
        );
        break;
      }
      prevFirstAsin = firstAsin;

      let newCount = 0;
      for (const item of items) {
        const originType = String(item?.originType || "").toLowerCase();
        if (originType.includes("sample")) continue;
        const asin = item?.asin;
        if (asin) {
          if (seenAsins.has(asin)) continue;
          seenAsins.add(asin);
        }
        collected.push(item);
        newCount++;
      }

      if (newCount === 0) {
        console.log("[Kindle所有本抽出] 新規ASINが0件のため終了します。");
        break;
      }

      let hasMore;
      if (knownTotal > 0) {
        hasMore = startIndex + items.length < knownTotal;
      } else {
        hasMore =
          payload?.hasMoreItems === true ||
          payload?.hasMore === true ||
          items.length >= BATCH_SIZE;
      }

      const progress = knownTotal > 0 ? `${collected.length} / ${knownTotal}` : `${collected.length}`;
      console.log(
        `[Kindle所有本抽出] 取得済み: ${progress} 件 (このページ: ${items.length} 件 / 新規: ${newCount} 件, hasMore=${hasMore})`
      );

      if (!hasMore) {
        break;
      }

      startIndex += items.length;
      await sleep(WAIT_MS);
    }

    return { items: collected, failed: false, responseMeta };
  }

  function downloadJson(obj, filename) {
    const jsonText = JSON.stringify(obj, null, 2);
    const blob = new Blob([jsonText], { type: "application/json;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  async function main() {
    if (!location.hostname.includes("amazon.")) {
      console.error(
        "[Kindle所有本抽出] Amazon の「コンテンツと端末の管理」ページ上で実行してください。\n" +
          "例: https://www.amazon.co.jp/hz/mycd/digital-console/contentlist/booksAll/dateDsc/"
      );
      return;
    }

    const csrfToken = findCsrfToken();
    if (!csrfToken) {
      console.error(
        "[Kindle所有本抽出] csrfToken が見つかりませんでした。\n" +
          "Amazon にログインした状態で「コンテンツと端末の管理」ページを開いてから再実行してください。\n" +
          "URL: https://www.amazon.co.jp/hz/mycd/digital-console/contentlist/booksAll/dateDsc/"
      );
      return;
    }

    const clientId = findClientId();
    console.log(`[Kindle所有本抽出] 開始 (origin=${ORIGIN}, clientId=${clientId})`);

    const devices = await fetchDevices(csrfToken, clientId);
    await sleep(WAIT_MS);

    let items = [];
    let responseMeta = null;
    let firstError = null;
    try {
      const result = await fetchBooksForType("Ebook", csrfToken, clientId);
      if (result.failed) {
        console.warn(
          "[Kindle所有本抽出] contentType=Ebook で失敗応答が返ったため KindleBook で再試行します..."
        );
        const fallback = await fetchBooksForType("KindleBook", csrfToken, clientId);
        items = fallback.items;
        responseMeta = fallback.responseMeta;
      } else {
        items = result.items;
        responseMeta = result.responseMeta;
      }
    } catch (err) {
      firstError = err;
      console.warn(
        `[Kindle所有本抽出] contentType=Ebook でエラー (${err.message})。KindleBook で再試行します...`
      );
      try {
        const fallback = await fetchBooksForType("KindleBook", csrfToken, clientId);
        items = fallback.items;
        responseMeta = fallback.responseMeta;
      } catch (err2) {
        console.error(
          `[Kindle所有本抽出] 所有本一覧の取得に失敗しました。\nEbook: ${firstError.message}\nKindleBook: ${err2.message}`
        );
        return;
      }
    }

    const byOrigin = {};
    for (const item of items) {
      const key = String(item?.originType || "(不明)");
      byOrigin[key] = (byOrigin[key] || 0) + 1;
    }

    const output = {
      schema_version: 1,
      source: "amazon_mycd_books",
      exported_at: new Date().toISOString(),
      origin: ORIGIN,
      devices,
      response_meta: responseMeta,
      total_count: items.length,
      items,
    };

    const filename = "kindle_books_raw.json";
    downloadJson(output, filename);

    console.log("========================================");
    console.log(`[Kindle所有本抽出] 完了！ ${filename} をダウンロードしました。`);
    console.log(`  所有本件数: ${items.length}`);
    console.log("  区分別内訳:", byOrigin);
    console.log(`  登録端末数: ${devices.length}`);
    if (items.length > 0 && items[0] && typeof items[0] === "object") {
      console.log("  先頭アイテムのキー:", Object.keys(items[0]));
    }
    console.log("次のコマンドで CSV / HTML を生成できます:");
    console.log("  python lister.py --books --open");
    console.log("========================================");
  }

  main().catch((err) => {
    console.error("[Kindle所有本抽出] 予期せぬエラー:", err);
  });
})();
