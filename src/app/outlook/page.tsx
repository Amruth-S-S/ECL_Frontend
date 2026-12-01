// Standalone Outlook → PostgreSQL Sync page at /outlook
// (the same screen is also shown in the Container page under the "Mail Extraction" tab)
import OutlookSync from "./OutlookSync";

export const metadata = { title: "Outlook Sync", description: "Pull Outlook mail into PostgreSQL" };

export default function OutlookPage() {
  return <OutlookSync />;
}
