import type { McpServer } from "@modelcontextprotocol/server";
import { registerCalendarTools } from "./calendar";
import { registerContactTools } from "./contacts";
import { registerFileTools } from "./files";
import { registerGenericTools } from "./generic";
import { registerMailTools } from "./mail";
import { registerMeetingTools } from "./meetings";
import { registerPeopleTools } from "./people";
import { registerTeamsTools } from "./teams";

export function registerAllTools(server: McpServer) {
  registerMailTools(server);
  registerCalendarTools(server);
  registerContactTools(server);
  registerMeetingTools(server);
  registerTeamsTools(server);
  registerFileTools(server);
  registerPeopleTools(server);
  registerGenericTools(server);
}
