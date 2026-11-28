import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { enc, principal } from "../lib/graph";
import { compact, defineTool, mailboxParam } from "./helpers";

const SELECT = "id,displayName,givenName,surname,emailAddresses,businessPhones,mobilePhone,companyName,jobTitle,businessAddress,categories,personalNotes,parentFolderId";

function base(mailbox?: string, folderId?: string) {
  const p = principal(mailbox);
  return folderId ? `${p}/contactFolders/${enc(folderId)}/contacts` : `${p}/contacts`;
}

const fields = {
  given_name: z.string().optional(),
  surname: z.string().optional(),
  display_name: z.string().optional(),
  emails: z.array(z.string()).optional().describe("Email addresses (replaces existing on update)"),
  business_phone: z.string().optional(),
  mobile_phone: z.string().optional(),
  company: z.string().optional(),
  job_title: z.string().optional(),
  notes: z.string().optional(),
  categories: z.array(z.string()).optional(),
};

function build(a: z.infer<z.ZodObject<typeof fields>>) {
  return compact({
    givenName: a.given_name,
    surname: a.surname,
    displayName: a.display_name,
    emailAddresses: a.emails?.map((address) => ({ address, name: a.display_name ?? address })),
    businessPhones: a.business_phone !== undefined ? [a.business_phone] : undefined,
    mobilePhone: a.mobile_phone,
    companyName: a.company,
    jobTitle: a.job_title,
    personalNotes: a.notes,
    categories: a.categories,
  });
}

export function registerContactTools(server: McpServer) {
  defineTool(
    server,
    "contacts_search",
    {
      title: "Search contacts",
      description: "Find Outlook contacts in your mailbox or a shared mailbox, by name, company or exact email. Omit query to list.",
      input: z.object({
        mailbox: mailboxParam,
        query: z.string().optional(),
        folder_id: z.string().optional().describe("Contact folder id; omit for the default Contacts folder"),
        top: z.number().int().min(1).max(100).default(25),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      let filter: string | undefined;
      if (a.query) {
        const q = a.query.replace(/'/g, "''");
        filter = q.includes("@")
          ? `emailAddresses/any(e:e/address eq '${q}')`
          : `startswith(displayName,'${q}') or startswith(givenName,'${q}') or startswith(surname,'${q}') or startswith(companyName,'${q}')`;
      }
      const r = await graph.get(base(a.mailbox, a.folder_id), { $select: SELECT, $top: a.top, $filter: filter, $orderby: filter ? undefined : "displayName" });
      return { contacts: r.value, next_link: r["@odata.nextLink"] };
    },
  );

  defineTool(
    server,
    "contact_folders_list",
    {
      title: "List contact folders",
      description: "List contact folders in your mailbox or a shared mailbox.",
      input: z.object({ mailbox: mailboxParam }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => (await graph.get(`${principal(a.mailbox)}/contactFolders`, { $select: "id,displayName,parentFolderId" })).value,
  );

  defineTool(
    server,
    "contact_create",
    {
      title: "Create contact",
      description: "Add an Outlook contact to your mailbox or a shared mailbox.",
      input: z.object({ mailbox: mailboxParam, folder_id: z.string().optional(), ...fields }),
    },
    async (a, { graph }) => {
      const c = await graph.post(base(a.mailbox, a.folder_id), build(a));
      return { id: c.id, displayName: c.displayName, emailAddresses: c.emailAddresses };
    },
  );

  defineTool(
    server,
    "contact_update",
    {
      title: "Update contact",
      description: "Change fields on an Outlook contact. Only fields you pass change.",
      input: z.object({ contact_id: z.string(), mailbox: mailboxParam, ...fields }),
      annotations: { idempotentHint: true },
    },
    async (a, { graph }) => graph.patch(`${principal(a.mailbox)}/contacts/${enc(a.contact_id)}`, build(a)),
  );

  defineTool(
    server,
    "contact_delete",
    {
      title: "Delete contact",
      description: "Delete an Outlook contact. Confirm with the user first.",
      input: z.object({ contact_id: z.string(), mailbox: mailboxParam }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      await graph.delete(`${principal(a.mailbox)}/contacts/${enc(a.contact_id)}`);
      return { deleted: true };
    },
  );
}
