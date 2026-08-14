// app/api/vacancies/route.ts
//
// Server-side proxy for GOV.UK's "Display Advert API" (Find an Apprenticeship).
// Source of truth used to write this: the live OpenAPI spec at
// https://developer.apprenticeships.education.gov.uk/Documentation/display-advert-api-v2/description
//
// Why this has to be a server route, not a browser fetch:
// GOV.UK explicitly disable CORS on this API and say to poll it server-side into
// your own data store, rather than calling it live from a website. That's also
// where the API key has to live — it's not something that can ever ship to the
// client.
//
// Why this can't pull "everything in one request":
// This endpoint returns up to 100 vacancies per page. Getting all of them at
// ~4,000+ live listings, one page per second (to respect GOV.UK's rate limit),
// would take well over an hour — no serverless function stays alive that long
// (Vercel Hobby cuts off around 10s, Pro around 60s by default). So this route
// fetches ONE BOUNDED BATCH per call (`maxPages`, default 8 — about 8 seconds)
// and returns a `nextPage` cursor. To backfill everything, call this route
// repeatedly (e.g. from a Vercel Cron job) passing `nextPage` back in as
// `startPage`, writing each batch into your own database, until `hasMore` is
// false. Your app then reads vacancies from that database, not from GOV.UK on
// every page load.
//
// Setup:
//   1. Get an API key: https://developer.apprenticeships.education.gov.uk/third-party-accounts/register
//   2. Add it to your environment as GOVUK_APPRENTICESHIP_API_KEY
//      (.env.local for dev, Vercel project settings for production)
//
// Example calls:
//   GET /api/vacancies?routes=Engineering and manufacturing&maxPages=8
//   GET /api/vacancies?routes=Engineering and manufacturing&startPage=9&maxPages=8   (continuing a backfill)
//   GET /api/vacancies?employer=rolls-royce                                          (client-side filter, applied after fetch — see note below)
//
// Note on the `employer` and `Routes` filters:
// The API's actual query parameters (confirmed against the spec above) are:
// NationWideOnly, PageNumber, PageSize, Routes (max 2 values), Lat, Lon,
// DistanceInMiles, Sort, PostedInLastNumberOfDays, StandardLarsCode,
// FilterBySubscription. There is no free-text employer-name or town-name filter
// server-side, so `employer` here is applied by filtering the results this
// route already fetched — it narrows what you get back, it doesn't reduce how
// many GOV.UK requests are made.

import { NextRequest, NextResponse } from "next/server";

const API_BASE = "https://api.apprenticeships.education.gov.uk/vacancies";
const API_VERSION = "2"; // v1 was retired 1 April 2026.
const RATE_LIMIT_DELAY_MS = 1000; // 1 request/second, to stay well under GOV.UK's stated 150-requests-per-5-minutes limit.
const DEFAULT_PAGE_SIZE = 100; // largest practical page size — minimises requests needed.
const DEFAULT_MAX_PAGES = 8; // ~8s of calls per invocation — safe under a 10s Hobby-tier function timeout.
const MAX_ROUTES_PER_CALL = 2; // hard limit imposed by the GOV.UK API itself.

type Vacancy = Record<string, unknown> & { vacancyReference?: string; employerName?: string };

interface VacancyPageResponse {
  vacancies: Vacancy[];
  total: number;
  totalFiltered: number;
  totalPages: number;
}

function sleep(ms: number) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function fetchPage(
  routes: string[],
  pageNumber: number,
  pageSize: number,
  passthroughParams: URLSearchParams
): Promise<VacancyPageResponse> {
  const apiKey = process.env.GOVUK_APPRENTICESHIP_API_KEY;
  if (!apiKey) {
    throw new Error(
      "Missing GOVUK_APPRENTICESHIP_API_KEY environment variable. Get a key at " +
        "https://developer.apprenticeships.education.gov.uk/third-party-accounts/register"
    );
  }

  const params = new URLSearchParams(passthroughParams);
  params.set("PageNumber", String(pageNumber));
  params.set("PageSize", String(pageSize));
  routes.forEach((route) => params.append("Routes", route));

  const response = await fetch(`${API_BASE}/vacancy?${params.toString()}`, {
    headers: {
      "Ocp-Apim-Subscription-Key": apiKey,
      "X-Version": API_VERSION,
    },
    cache: "no-store",
  });

  if (!response.ok) {
    const body = await response.text().catch(() => "");
    throw new Error(`GOV.UK vacancies API returned ${response.status}: ${body || response.statusText}`);
  }

  return response.json() as Promise<VacancyPageResponse>;
}

export async function GET(request: NextRequest) {
  const { searchParams } = new URL(request.url);

  const routes = (searchParams.get("routes") ?? "")
    .split(",")
    .map((r) => r.trim())
    .filter(Boolean);

  if (routes.length > MAX_ROUTES_PER_CALL) {
    return NextResponse.json(
      {
        error: `GOV.UK's API accepts at most ${MAX_ROUTES_PER_CALL} "Routes" values per call. Split "${routes.join(
          ", "
        )}" into separate requests, one per category (or pair of categories).`,
      },
      { status: 400 }
    );
  }

  const startPage = Math.max(1, Number(searchParams.get("startPage") ?? 1));
  const maxPages = Math.max(1, Math.min(20, Number(searchParams.get("maxPages") ?? DEFAULT_MAX_PAGES)));
  const pageSize = Math.max(1, Math.min(100, Number(searchParams.get("pageSize") ?? DEFAULT_PAGE_SIZE)));
  const employerFilter = searchParams.get("employer")?.toLowerCase().trim() || null;

  // Forward GOV.UK's own supported filters straight through, untouched.
  const passthroughParams = new URLSearchParams();
  (["lat", "lon", "distanceInMiles", "postedInLastNumberOfDays", "sort", "nationWideOnly"] as const).forEach(
    (key) => {
      const value = searchParams.get(key);
      if (value) passthroughParams.set(key[0].toUpperCase() + key.slice(1), value);
    }
  );

  const allVacancies: Vacancy[] = [];
  let requestsMade = 0;
  let totalPages = 0;
  let hasMore = false;
  let page = startPage;

  try {
    for (let i = 0; i < maxPages; i++) {
      if (requestsMade > 0) await sleep(RATE_LIMIT_DELAY_MS);

      const data = await fetchPage(routes, page, pageSize, passthroughParams);
      requestsMade += 1;
      totalPages = data.totalPages;
      allVacancies.push(...(data.vacancies ?? []));

      const isLastPage = page >= data.totalPages;
      if (isLastPage) break;
      if (i === maxPages - 1) hasMore = true;
      page += 1;
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : "Failed to fetch vacancies from GOV.UK.";
    return NextResponse.json({ error: message }, { status: 502 });
  }

  // vacancyReference is GOV.UK's own unique ID — dedupe on it in case a page shifted between requests.
  const deduped = Array.from(new Map(allVacancies.map((v) => [v.vacancyReference, v])).values());

  const filtered = employerFilter
    ? deduped.filter((v) => (v.employerName as string | undefined)?.toLowerCase().includes(employerFilter))
    : deduped;

  return NextResponse.json({
    vacancies: filtered,
    meta: {
      requestsMade,
      pagesFetched: { from: startPage, to: page },
      totalPages,
      nextPage: hasMore ? page + 1 : null,
      hasMore,
    },
  });
}
