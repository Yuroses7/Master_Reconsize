// MCP server ขั้นต่ำ (Streamable HTTP, stateless) สำหรับทดสอบกับ ADK agent
// ไม่มี dependency: ตอบ JSON-RPC ตรง ๆ  ข้อมูลเป็น "ข้อมูลจำลอง" ทั้งหมด
const SERVER = { name: "finance-mcp-cloudflare", version: "1.0.0" };
const PROTOCOL = "2025-03-26";

// ตัวเลขจากผล clean ข้อมูลจำลอง KTC (ค่าคงที่ ไม่ได้อ่านจากไฟล์จริง)
const MOCK_SUMMARY = {
  note: "mock data (static) - not read from real files",
  datasets: {
    customers: { raw_rows: 260, clean_rows: 250 },
    accounts: { raw_rows: 355, clean_rows: 347 },
    transactions: { raw_rows: 12618, clean_rows: 12274 },
    income_statements: { raw_rows: 1344, clean_rows: 1331 },
    billing: { raw_rows: 1947, clean_rows: 1919 },
  },
  reconciliation_credit_card: { PASS: 1098, FAIL: 333, REVIEW: 69 },
};

const TOOLS = [
  {
    name: "get_server_info",
    description: "Return server name, version and current UTC time. Use to check that the MCP connection works.",
    inputSchema: { type: "object", properties: {}, additionalProperties: false },
  },
  {
    name: "echo",
    description: "Return the given text unchanged. For connectivity tests.",
    inputSchema: {
      type: "object",
      properties: { text: { type: "string", description: "text to echo back" } },
      required: ["text"],
      additionalProperties: false,
    },
  },
  {
    name: "get_mock_pipeline_summary",
    description:
      "Return a STATIC mock summary of the KTC data-cleaning pipeline (row counts per dataset and credit-card reconciliation PASS/FAIL/REVIEW). Optionally filter by dataset name.",
    inputSchema: {
      type: "object",
      properties: {
        dataset: {
          type: "string",
          description: "customers | accounts | transactions | income_statements | billing (omit for all)",
        },
      },
      additionalProperties: false,
    },
  },
];

const text = (obj) => ({
  content: [{ type: "text", text: typeof obj === "string" ? obj : JSON.stringify(obj, null, 2) }],
});

function callTool(name, args = {}) {
  switch (name) {
    case "get_server_info":
      return text({ ...SERVER, utc_time: new Date().toISOString() });
    case "echo":
      return text(String(args.text ?? ""));
    case "get_mock_pipeline_summary": {
      if (args.dataset) {
        const d = MOCK_SUMMARY.datasets[args.dataset];
        if (!d) return { ...text(`unknown dataset '${args.dataset}'`), isError: true };
        return text({ note: MOCK_SUMMARY.note, dataset: args.dataset, ...d });
      }
      return text(MOCK_SUMMARY);
    }
    default:
      return null;
  }
}

const json = (body, status = 200, extra = {}) =>
  new Response(JSON.stringify(body), {
    status,
    headers: { "content-type": "application/json", ...extra },
  });

const rpcError = (id, code, message) => ({ jsonrpc: "2.0", id: id ?? null, error: { code, message } });

function handleMessage(msg) {
  const { id, method, params } = msg;
  const isNotification = id === undefined;
  if (isNotification) return null; // notifications/initialized ฯลฯ ไม่ต้องตอบ
  switch (method) {
    case "initialize":
      return {
        jsonrpc: "2.0",
        id,
        result: {
          protocolVersion: params?.protocolVersion || PROTOCOL,
          capabilities: { tools: {} },
          serverInfo: SERVER,
        },
      };
    case "ping":
      return { jsonrpc: "2.0", id, result: {} };
    case "tools/list":
      return { jsonrpc: "2.0", id, result: { tools: TOOLS } };
    case "tools/call": {
      const out = callTool(params?.name, params?.arguments);
      if (!out) return rpcError(id, -32602, `Unknown tool: ${params?.name}`);
      return { jsonrpc: "2.0", id, result: out };
    }
    default:
      return rpcError(id, -32601, `Method not found: ${method}`);
  }
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);

    if (url.pathname === "/" || url.pathname === "/health") {
      return json({ ok: true, ...SERVER, mcp_endpoint: "/mcp" });
    }
    if (url.pathname !== "/mcp") return json({ error: "not found" }, 404);

    // auth: ถ้าตั้ง MCP_TOKEN ไว้ ต้องส่ง Authorization: Bearer <token>
    if (env.MCP_TOKEN) {
      if (request.headers.get("authorization") !== `Bearer ${env.MCP_TOKEN}`) {
        return json({ error: "unauthorized" }, 401);
      }
    }

    if (request.method === "GET" || request.method === "DELETE") {
      // ไม่มี server-initiated stream / session
      return new Response(null, { status: 405, headers: { allow: "POST" } });
    }
    if (request.method !== "POST") return new Response(null, { status: 405, headers: { allow: "POST" } });

    let body;
    try {
      body = await request.json();
    } catch {
      return json(rpcError(null, -32700, "Parse error"), 400);
    }

    if (Array.isArray(body)) {
      const results = body.map(handleMessage).filter(Boolean);
      return results.length ? json(results) : new Response(null, { status: 202 });
    }
    const result = handleMessage(body);
    return result ? json(result) : new Response(null, { status: 202 });
  },
};
