import { pgTable, text, timestamp, uuid, decimal, varchar, jsonb } from "drizzle-orm/pg-core";
import { relations } from "drizzle-orm";

export const users = pgTable("users", {
  id: uuid("id").primaryKey().defaultRandom(),
  name: text("name").notNull(),
  email: text("email").notNull().unique(),
  createdAt: timestamp("created_at").defaultNow().notNull(),
});

export const fundReports = pgTable("fund_reports", {
  id: uuid("id").primaryKey().defaultRandom(),
  userId: uuid("user_id").references(() => users.id).notNull(),
  reportDate: timestamp("report_date").defaultNow().notNull(),
  
  receivedAmount: decimal("received_amount", { precision: 19, scale: 4 }).notNull().default("0"),
  paidAmount: decimal("paid_amount", { precision: 19, scale: 4 }).notNull().default("0"),
  systemBalance: decimal("system_balance", { precision: 19, scale: 4 }).notNull().default("0"),
  
  fundData: jsonb("fund_data").notNull(),
  
  totalActualBalance: decimal("total_actual_balance", { precision: 19, scale: 4 }).notNull().default("0"),
  difference: decimal("difference", { precision: 19, scale: 4 }).notNull().default("0"),
  
  createdAt: timestamp("created_at").defaultNow().notNull(),
});

export const cheques = pgTable("cheques", {
  id: uuid("id").primaryKey().defaultRandom(),
  reportId: uuid("report_id").references(() => fundReports.id),
  bankName: varchar("bank_name", { length: 255 }),
  amount: decimal("amount", { precision: 19, scale: 4 }).notNull(),
  chequeNumber: varchar("cheque_number", { length: 100 }),
  dueDate: timestamp("due_date"),
  createdAt: timestamp("created_at").defaultNow().notNull(),
});

export const usersRelations = relations(users, ({ many }) => ({
  reports: many(fundReports),
}));

export const fundReportsRelations = relations(fundReports, ({ one, many }) => ({
  user: one(users, {
    fields: [fundReports.userId],
    references: [users.id],
  }),
  cheques: many(cheques),
}));

export const chequesRelations = relations(cheques, ({ one }) => ({
  report: one(fundReports, {
    fields: [cheques.reportId],
    references: [fundReports.id],
  }),
}));
