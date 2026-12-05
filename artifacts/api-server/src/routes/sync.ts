import { Router, type IRouter } from "express";
import { and, asc, desc, eq, gt, ne, sql } from "drizzle-orm";
import { db, syncEventsTable } from "@workspace/db";
import { randomUUID } from "node:crypto";

const router: IRouter = Router();

// Financial synchronization is disabled unless an operator configures a server-side secret.
// Never expose this secret in the browser bundle or commit it to source control.
router.use((req, res, next) => {
  const expected = process.env.SYNC_API_TOKEN;
  if (!expected) {
    res.status(503).json({ error: "المزامنة متوقفة حتى ضبط SYNC_API_TOKEN في بيئة الخادم." });
    return;
  }
  if (req.header("x-sync-token") !== expected) {
    res.status(401).json({ error: "بيانات اعتماد المزامنة غير صحيحة." });
    return;
  }
  next();
});
const entityTypes = new Set([
  "customer", "supplier", "product", "material", "sale", "purchase",
  "cash", "inventoryMovement", "employee", "payroll", "partner",
  "asset", "profitAllocation", "journal",
]);
const isObject = (value: unknown): value is Record<string, unknown> =>
  !!value && typeof value === "object" && !Array.isArray(value);
const asText = (value: unknown) => typeof value === "string" ? value.trim() : "";
const asInt = (value: unknown) => Number.isSafeInteger(Number(value)) && Number(value) >= 0 ? Number(value) : -1;

function unavailable(res: any) {
  res.status(503).json({ error: "مخزن المزامنة الدائم غير متاح. تحقق من DATABASE_URL ثم نفّذ ترحيل قاعدة البيانات." });
}

router.get("/sync/status", async (_req, res): Promise<void> => {
  if (!db) { unavailable(res); return; }
  const [pending, applied] = await Promise.all([
    db.select({ id: syncEventsTable.id }).from(syncEventsTable).where(eq(syncEventsTable.status, "conflict")),
    db.select({ id: syncEventsTable.id }).from(syncEventsTable).where(eq(syncEventsTable.status, "applied")),
  ]);
  res.json({ enabled: true, pendingConflicts: pending.length, appliedEvents: applied.length });
});

router.post("/sync/push", async (req, res): Promise<void> => {
  if (!db) { unavailable(res); return; }
  const deviceId = asText(req.body?.deviceId);
  const events = req.body?.events;
  if (!deviceId || deviceId.length > 128 || !Array.isArray(events) || events.length > 500) {
    res.status(400).json({ error: "يلزم deviceId ومصفوفة أحداث لا تتجاوز 500 حدث." }); return;
  }
  const results: Array<Record<string, unknown>> = [];
  try {
    await db.transaction(async (tx: any) => {
      for (const input of events) {
        if (!isObject(input)) { results.push({ status: "rejected", reason: "invalid_event" }); continue; }
        const eventId = asText(input.eventId);
        const entityId = asText(input.entityId);
        const entityType = asText(input.entityType);
        const baseRevision = asInt(input.baseRevision);
        if (!eventId || eventId.length > 128 || !entityId || entityId.length > 128 ||
            !entityTypes.has(entityType) || baseRevision < 0 || !isObject(input.payload)) {
          results.push({ eventId: eventId || null, status: "rejected", reason: "invalid_fields" }); continue;
        }
        // Serialize writes for this record so concurrent offline devices cannot publish the same revision.
        await tx.execute(sql`SELECT pg_advisory_xact_lock(hashtext(${entityId}))`);
        const [duplicate] = await tx.select().from(syncEventsTable)
          .where(eq(syncEventsTable.eventId, eventId)).limit(1);
        if (duplicate) {
          results.push({ eventId, status: duplicate.status === "applied" ? "duplicate" : duplicate.status,
            revision: duplicate.revision, serverEventId: duplicate.eventId });
          continue;
        }
        const [latest] = await tx.select().from(syncEventsTable)
          .where(and(eq(syncEventsTable.entityId, entityId), eq(syncEventsTable.status, "applied")))
          .orderBy(desc(syncEventsTable.revision), desc(syncEventsTable.id)).limit(1);
        const currentRevision = latest?.revision ?? 0;
        if (baseRevision !== currentRevision) {
          const [conflict] = await tx.insert(syncEventsTable).values({
            eventId, entityId, entityType, deviceId, baseRevision,
            revision: currentRevision + 1, payload: input.payload,
            status: "conflict", conflictId: latest?.id ?? null,
          }).returning();
          results.push({ eventId, status: "conflict", conflictId: conflict.id,
            currentRevision, baseRevision, currentPayload: latest?.payload ?? null });
          continue;
        }
        const [saved] = await tx.insert(syncEventsTable).values({
          eventId, entityId, entityType, deviceId, baseRevision,
          revision: currentRevision + 1, payload: input.payload, status: "applied",
        }).returning();
        results.push({ eventId, status: "applied", revision: saved.revision, cursor: saved.id });
      }
    });
    res.json({ ok: true, results });
  } catch (error) {
    res.status(500).json({ error: error instanceof Error ? error.message : "فشل حفظ أحداث المزامنة" });
  }
});

router.get("/sync/pull", async (req, res): Promise<void> => {
  if (!db) { unavailable(res); return; }
  const deviceId = asText(req.query.deviceId);
  const cursor = asInt(req.query.cursor ?? 0);
  const limitValue = Number(req.query.limit ?? 200);
  const limit = Number.isSafeInteger(limitValue) ? Math.min(Math.max(limitValue, 1), 500) : 200;
  if (!deviceId || cursor < 0) { res.status(400).json({ error: "deviceId وcursor غير صحيحين." }); return; }
  const rows = await db.select().from(syncEventsTable)
    .where(and(gt(syncEventsTable.id, cursor), eq(syncEventsTable.status, "applied"), ne(syncEventsTable.deviceId, deviceId)))
    .orderBy(asc(syncEventsTable.id)).limit(limit);
  res.json({
    events: rows.map((row: any) => ({
      cursor: row.id, eventId: row.eventId, entityId: row.entityId,
      entityType: row.entityType, revision: row.revision, baseRevision: row.baseRevision,
      payload: row.payload, createdAt: row.createdAt,
    })),
    nextCursor: rows.length ? rows[rows.length - 1].id : cursor,
    hasMore: rows.length === limit,
  });
});

router.get("/sync/conflicts", async (req, res): Promise<void> => {
  if (!db) { unavailable(res); return; }
  const deviceId = asText(req.query.deviceId);
  const rows = await db.select().from(syncEventsTable)
    .where(eq(syncEventsTable.status, "conflict"))
    .orderBy(asc(syncEventsTable.id)).limit(500);
  res.json({ conflicts: rows.filter((row: any) => !deviceId || row.deviceId === deviceId) });
});

router.post("/sync/conflicts/:id/resolve", async (req, res): Promise<void> => {
  if (!db) { unavailable(res); return; }
  const conflictId = Number(req.params.id);
  const action = asText(req.body?.action);
  const resolver = asText(req.body?.resolverDeviceId);
  if (!Number.isSafeInteger(conflictId) || conflictId <= 0 || !resolver ||
      !["keep_server", "use_incoming", "manual"].includes(action)) {
    res.status(400).json({ error: "بيانات حل التعارض غير صحيحة." }); return;
  }
  try {
    const result = await db.transaction(async (tx: any) => {
      const [conflict] = await tx.select().from(syncEventsTable)
        .where(eq(syncEventsTable.id, conflictId)).limit(1);
      if (!conflict || conflict.status !== "conflict") throw new Error("التعارض غير موجود أو تم حله بالفعل.");
      const [latest] = await tx.select().from(syncEventsTable)
        .where(and(eq(syncEventsTable.entityId, conflict.entityId), eq(syncEventsTable.status, "applied")))
        .orderBy(desc(syncEventsTable.revision), desc(syncEventsTable.id)).limit(1);
      let resolvedPayload: unknown = latest?.payload;
      if (action === "use_incoming") resolvedPayload = conflict.payload;
      if (action === "manual") {
        if (!isObject(req.body?.payload)) throw new Error("يلزم إرسال payload يدوي صحيح.");
        resolvedPayload = req.body.payload;
      }
      if (action !== "keep_server") {
        await tx.insert(syncEventsTable).values({
          eventId: randomUUID(), entityId: conflict.entityId, entityType: conflict.entityType,
          deviceId: resolver, baseRevision: latest?.revision ?? 0,
          revision: (latest?.revision ?? 0) + 1, payload: resolvedPayload,
          status: "applied", conflictId: conflict.id,
        });
      }
      await tx.update(syncEventsTable).set({ status: "resolved" }).where(eq(syncEventsTable.id, conflict.id));
      return { conflictId, status: "resolved", action, resultingRevision: action === "keep_server" ? (latest?.revision ?? 0) : (latest?.revision ?? 0) + 1 };
    });
    res.json(result);
  } catch (error) {
    res.status(409).json({ error: error instanceof Error ? error.message : "تعذر حل التعارض" });
  }
});

export default router;
