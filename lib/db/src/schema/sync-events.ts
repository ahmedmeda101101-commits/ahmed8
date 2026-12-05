import { index, integer, jsonb, pgTable, serial, text, timestamp, uniqueIndex } from "drizzle-orm/pg-core";

/**
 * Append-only synchronization ledger shared by the offline Excel workbook and ERP.
 * A row is either an accepted canonical event or a pending conflict.
 */
export const syncEventsTable = pgTable("sync_events", {
  id: serial("id").primaryKey(),
  eventId: text("event_id").notNull(),
  entityId: text("entity_id").notNull(),
  entityType: text("entity_type").notNull(),
  deviceId: text("device_id").notNull(),
  baseRevision: integer("base_revision").notNull(),
  revision: integer("revision").notNull(),
  payload: jsonb("payload").notNull(),
  status: text("status").notNull().default("applied"),
  conflictId: integer("conflict_id"),
  createdAt: timestamp("created_at", { withTimezone: true }).notNull().defaultNow(),
}, (table) => ({
  eventIdUnique: uniqueIndex("sync_events_event_id_uq").on(table.eventId),
  entityRevisionIdx: index("sync_events_entity_revision_idx").on(table.entityId, table.revision),
  statusCursorIdx: index("sync_events_status_cursor_idx").on(table.status, table.id),
}));

export type SyncEventRow = typeof syncEventsTable.$inferSelect;
