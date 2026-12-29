import { test } from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import { Throttle, ThrottleWaitError } from "../../dist/graph/throttle.js";
import { parseLocations, locationBase, LocationMap } from "../../dist/graph/locations.js";
import { parseMultipart, boundaryOf } from "../../dist/graph/multipart.js";
import { GraphClient, GraphError } from "../../dist/graph/client.js";
import { pollOperation } from "../../dist/graph/operations.js";

// ---- throttle ----
function fakeClock() {
  let t = 0;
  return { now: () => t, sleep: async (ms) => void (t += ms), at: () => t };
}

test("throttle: 120 per minute, the 121st waits for the window", async () => {
  const c = fakeClock();
  const th = new Throttle({ concurrency: 5, perMinute: 120, perHour: 400, now: c.now, sleep: c.sleep });
  for (let i = 0; i < 120; i++) await th.run(async () => {});
  assert.equal(c.at(), 0);
  await th.run(async () => {});
  assert.equal(c.at(), 60_000);
});

test("throttle: hourly budget of 400 blocks until the hour rolls", async () => {
  const c = fakeClock();
  const th = new Throttle({ concurrency: 5, perMinute: 120, perHour: 400, now: c.now, sleep: c.sleep });
  for (let i = 0; i < 400; i++) {
    await th.run(async () => {});
    if (i % 100 === 99) await c.sleep(60_000); // keep the minute bucket empty
  }
  assert.ok(c.at() < 3_600_000);
  await th.run(async () => {});
  assert.ok(c.at() >= 3_600_000);
});

test("throttle: never more than N concurrent", async () => {
  const th = new Throttle({ concurrency: 5, perMinute: 1000, perHour: 1000 });
  let active = 0;
  let peak = 0;
  await Promise.all(
    Array.from({ length: 20 }, () =>
      th.run(async () => {
        peak = Math.max(peak, ++active);
        await new Promise((r) => setTimeout(r, 5));
        active--;
      }),
    ),
  );
  assert.equal(peak, 5);
});

test("throttle: a wait longer than maxWaitMs fails fast", async () => {
  const c = fakeClock();
  const th = new Throttle({ concurrency: 5, perMinute: 2, perHour: 400, maxWaitMs: 10_000, now: c.now, sleep: c.sleep });
  await th.run(async () => {});
  await th.run(async () => {});
  await assert.rejects(th.run(async () => {}), ThrottleWaitError);
});

// ---- locations ----
test("locations: parse, default, site ids with commas, invalid", () => {
  assert.deepEqual(parseLocations(undefined), ["me"]);
  assert.deepEqual(parseLocations("me, groups/g1 ,sites/contoso.sharepoint.com,guid1,guid2"), ["me", "groups/g1", "sites/contoso.sharepoint.com,guid1,guid2"]);
  assert.deepEqual(parseLocations("sites/s1/onenote"), ["sites/s1"]);
  assert.throws(() => parseLocations("users/x"), /Invalid OneNote location/);
  assert.equal(locationBase("groups/g1"), "groups/g1/onenote");
  const m = new LocationMap();
  m.remember("sec-1", "groups/g1");
  assert.equal(m.of("sec-1", "me"), "groups/g1");
  assert.equal(m.of("other", "me"), "me");
});

// ---- multipart ----
test("multipart: quoted boundary, CRLF, binary part", () => {
  const bin = Buffer.from([0, 1, 2, 13, 10, 255]);
  const body = Buffer.concat([
    Buffer.from('--b1\r\nContent-Type: text/html\r\nContent-Disposition: form-data; name="Presentation"\r\n\r\n<p>hi</p>\r\n--b1\r\nContent-Type: application/inkml+xml\r\nContent-Disposition: form-data; name="ink"\r\n\r\n'),
    bin,
    Buffer.from("\r\n--b1--\r\n"),
  ]);
  const ct = 'multipart/form-data; boundary="b1"';
  assert.equal(boundaryOf(ct), "b1");
  const parts = parseMultipart(body, ct);
  assert.equal(parts.length, 2);
  assert.equal(parts[0].name, "Presentation");
  assert.equal(parts[0].data.toString(), "<p>hi</p>");
  assert.equal(parts[1].contentType, "application/inkml+xml");
  assert.deepEqual([...parts[1].data], [...bin]);
});

test("multipart: LF endings and a non-multipart answer", () => {
  const parts = parseMultipart(Buffer.from("--x\nContent-Type: text/plain\n\nabc\n--x--\n"), "multipart/mixed; boundary=x");
  assert.equal(parts[0].data.toString(), "abc");
  assert.equal(parseMultipart(Buffer.from("<html/>"), "text/html"), undefined);
});

// ---- client retry policy against a local server ----
async function withServer(handler, fn) {
  const calls = [];
  const server = http.createServer((req, res) => {
    calls.push(`${req.method} ${req.url}`);
    req.resume();
    req.on("end", () => handler(req, res, calls.length));
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  const root = `http://127.0.0.1:${server.address().port}/v1.0`;
  const cfg = { graphRoot: root, basePath: "me/onenote", allowedHosts: new Set([new URL(root).host]), concurrency: 5, hourlyRequestBudget: 400 };
  const auth = { getToken: async () => "t", usesStaticToken: true };
  const sleeps = [];
  const client = new GraphClient(cfg, auth, { sleep: async (ms) => void sleeps.push(ms) });
  try {
    await fn(client, calls, sleeps);
  } finally {
    server.closeAllConnections();
    server.close();
  }
}
const err = (res, status, headers = {}) => {
  res.writeHead(status, { "content-type": "application/json", ...headers });
  res.end(JSON.stringify({ error: { code: "x", message: "boom" } }));
};
const ok = (res, body = "{}") => {
  res.writeHead(200, { "content-type": "application/json" });
  res.end(body);
};

test("client: a 504 on PATCH is not retried and says the write may have been applied", async () => {
  await withServer((req, res) => err(res, 504), async (client, calls) => {
    await assert.rejects(client.request("PATCH", "pages/p1/content", { json: [] }), (e) => e instanceof GraphError && e.status === 504 && /already have been applied/.test(e.message));
    assert.equal(calls.length, 1);
  });
});

test("client: 503 on POST and DELETE is not retried either", async () => {
  await withServer((req, res) => err(res, 503), async (client, calls) => {
    await assert.rejects(client.request("POST", "sections/s/pages", { body: "x" }));
    await assert.rejects(client.request("DELETE", "pages/p1"));
    assert.equal(calls.length, 2);
  });
});

test("client: a 503 on GET is retried", async () => {
  await withServer((req, res, n) => (n < 3 ? err(res, 503) : ok(res)), async (client, calls, sleeps) => {
    await client.get("notebooks");
    assert.equal(calls.length, 3);
    assert.deepEqual(sleeps, [1000, 2000]);
  });
});

test("client: 429 without Retry-After backs off 1,2,4 s for a write, then succeeds", async () => {
  await withServer((req, res, n) => (n < 4 ? err(res, 429) : ok(res)), async (client, calls, sleeps) => {
    await client.json("PATCH", "pages/p/content", { json: [] });
    assert.equal(calls.length, 4);
    assert.deepEqual(sleeps, [1000, 2000, 4000]);
  });
});

test("client: Retry-After is honoured and capped at 60 s; gives up after 4 tries", async () => {
  await withServer((req, res) => err(res, 429, { "retry-after": "120" }), async (client, calls, sleeps) => {
    await assert.rejects(client.get("notebooks"), (e) => e.status === 429);
    assert.equal(calls.length, 4);
    assert.deepEqual(sleeps, [60_000, 60_000, 60_000]);
  });
});

test("client: error 10008 hint names the 5000-item library limit", async () => {
  await withServer((req, res) => (res.writeHead(400, { "content-type": "application/json" }), res.end(JSON.stringify({ error: { code: "10008", message: "x" } }))), async (client) => {
    await assert.rejects(client.get("notebooks"), /more than 5000/);
  });
});

// ---- operations ----
test("operations: polls until completed, throws on failed", async () => {
  let n = 0;
  await withServer((req, res) => {
    n++;
    ok(res, JSON.stringify(n < 3 ? { status: "Running" } : { status: "Completed", resourceLocation: "loc" }));
  }, async (client) => {
    const sleeps = [];
    const op = await pollOperation(client, "operations/o1", { sleep: async (ms) => void sleeps.push(ms) });
    assert.equal(op.resourceLocation, "loc");
    assert.deepEqual(sleeps, [1000, 2000]);
  });
  await withServer((req, res) => ok(res, JSON.stringify({ status: "Failed", error: { code: "c", message: "nope" } })), async (client) => {
    await assert.rejects(pollOperation(client, "operations/o2"), /nope/);
  });
});

test("client: a just created page that answers 404 is retried; other 404s and deleted pages are not", async () => {
  await withServer((req, res, n) => (req.url.includes("new") && n === 3 ? ok(res, '{"id":"new"}') : req.method === "DELETE" ? ok(res) : err(res, 404)), async (client, calls, sleeps) => {
    client.settle("new!1");
    assert.deepEqual(await client.get("pages/new!1"), { id: "new" });
    assert.deepEqual(sleeps, [1000, 2000]);
    await assert.rejects(client.get("pages/old"), GraphError);
    assert.equal(calls.length, 4);
    await client.json("DELETE", "pages/new!1");
    await assert.rejects(client.get("pages/new!1"), GraphError);
    assert.equal(calls.length, 6);
  });
});
