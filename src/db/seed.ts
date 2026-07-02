import { db } from "./index";
import { users } from "./schema";

async function seed() {
  console.log("Seeding...");
  
  const [user] = await db.insert(users).values({
    name: "بانکدار ۱",
    email: "banker@example.com",
  }).onConflictDoNothing().returning();

  console.log("Seeding complete!");
}

seed().catch(console.error);
