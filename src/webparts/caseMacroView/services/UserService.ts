import { getSP } from "../utils/spfx";
import "@pnp/sp/profiles"; // <-- important

export type Person = {
  display: string;  // "Jane Doe"
  login: string;    // claims/UPN (e.g., i:0#.f|membership|jane@contoso.com)
  email?: string;
};

export class UserService {
  /** Use SharePoint's ClientPeoplePicker (same engine as classic people picker) */
  static async searchPeople(q: string): Promise<Person[]> {
    const term = (q || "").trim();
    if (term.length < 2) return []; // avoid chatty calls

    const sp = getSP();

    // docs: https://learn.microsoft.com/sharepoint/dev/sp-add-ins/use-the-sharepoint-user-profile-and-social-rest-api
    const results: any[] = await (sp as any).profiles.clientPeoplePickerSearchUser({
      QueryString: term,
      MaximumEntitySuggestions: 10,
      AllowEmailAddresses: true,
      PrincipalType: 1,      // Users only (1=User, 4=SecurityGroup, 8=SharePointGroup, 2=DistributionList)
      PrincipalSource: 15,   // All sources
      EnableQuerySuggestions: true
    });

    return (results || []).map((r: any) => ({
      display: r.DisplayText || r.Description || r.EntityData?.Email || r.Key,
      login:   r.Key,                     // claims login (best for ensureUser)
      email:   r.EntityData?.Email || r.Description
    }));
  }

  /** Resolve to numeric SharePoint user Id (required for mvManagedById filtering) */
  static async ensureUserId(loginOrEmail: string): Promise<number> {
    const sp = getSP();
    const ensured = await (sp.web as any).ensureUser(loginOrEmail);
    const id: number = ensured?.data?.Id;
    if (!id) throw new Error("Unable to resolve SharePoint user Id");
    return id;
  }
}
