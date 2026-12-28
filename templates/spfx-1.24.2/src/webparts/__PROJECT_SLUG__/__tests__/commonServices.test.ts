jest.mock("@microsoft/sp-http", () => ({
  SPHttpClient: {
    configurations: { v1: {} }
  }
}));

import { type SPHttpClient } from "@microsoft/sp-http";
import { DocumentLibraryService } from "../services/DocumentLibraryService";
import { PersonFieldService } from "../services/PersonFieldService";
import { SharePointListService } from "../services/SharePointListService";
import {
  ensureOkResponse,
  parseJsonOrEmpty,
  SharePointApiError
} from "../utils/errorUtils";
import {
  appendQueryParam,
  buildListItemsUrl,
  buildODataQueryString,
  escapeODataString
} from "../utils/odataUtils";
import {
  extractEmailFromLoginName,
  isValidPositiveInteger,
  normalizeUserLogon,
  sanitizeFileName
} from "../utils/sanitizationUtils";

function mockResponse(
  status: number,
  body: string,
  statusText: string = "OK"
): {
  ok: boolean;
  status: number;
  statusText: string;
  headers: { get: () => null };
  text: () => Promise<string>;
} {
  return {
    ok: status >= 200 && status < 300,
    status,
    statusText,
    headers: { get: () => null },
    text: async () => body
  };
}

describe("OData and sanitization utilities", () => {
  it("escapes single quotes in OData string literals", () => {
    expect(escapeODataString("O'Brien's List")).toBe("O''Brien''s List");
  });

  it("builds query strings cleanly without empty clauses", () => {
    const qs = buildODataQueryString({
      select: ["Id", "Title"],
      expand: ["Author"],
      filter: "Status eq 'Open'",
      orderBy: "Created desc",
      top: 50
    });
    expect(qs).toBe("?$select=Id,Title&$expand=Author&$filter=Status eq 'Open'&$orderby=Created desc&$top=50");
    expect(buildODataQueryString({})).toBe("");
  });

  it("appends query params safely whether or not '?' already exists", () => {
    expect(appendQueryParam("", "$top", 100)).toBe("?$top=100");
    expect(appendQueryParam("$select=Id", "$top", 100)).toBe("?$select=Id&$top=100");
    expect(appendQueryParam("?$select=Id&$top=25", "$top", 100)).toBe("?$select=Id&$top=25");
  });

  it("builds list URLs with escaped list titles", () => {
    expect(buildListItemsUrl("https://contoso.sharepoint.com/sites/app/", "Team's Tasks")).toBe(
      "https://contoso.sharepoint.com/sites/app/_api/web/lists/getbytitle('Team''s Tasks')/items"
    );
  });

  it("normalizes claims logins and extracts guest UPN emails", () => {
    expect(normalizeUserLogon("i:0#.f|membership|Alice@Contoso.com ")).toBe("alice@contoso.com");
    expect(
      extractEmailFromLoginName("i:0#.f|membership|bob_partner.com#ext#@contoso.onmicrosoft.com")
    ).toBe("bob@partner.com");
    expect(isValidPositiveInteger(12)).toBe(true);
    expect(isValidPositiveInteger(0)).toBe(false);
    expect(isValidPositiveInteger(-5)).toBe(false);
    expect(isValidPositiveInteger(1.5)).toBe(false);
    expect(sanitizeFileName("report:Q1/2026?.pdf")).toBe("report_Q1_2026_.pdf");
  });
});

describe("Error handling utilities", () => {
  it("handles HTTP 204 and empty bodies safely", async () => {
    const empty204 = mockResponse(204, "", "No Content");
    expect(await parseJsonOrEmpty(empty204)).toBeUndefined();
    await expect(ensureOkResponse(empty204, "/api/test", "updateItem")).resolves.toBeUndefined();
  });

  it("throws typed SharePointApiError on non-OK OData error response", async () => {
    const errRes = mockResponse(
      400,
      JSON.stringify({ "odata.error": { message: { value: "Invalid field name" } } }),
      "Bad Request"
    );
    await expect(ensureOkResponse(errRes, "/api/test", "createItem")).rejects.toThrow(
      SharePointApiError
    );
  });
});

describe("PersonFieldService", () => {
  beforeEach(() => {
    PersonFieldService.clearCache();
  });

  it("formats single and multi-person payloads accurately", () => {
    expect(PersonFieldService.formatPersonFieldPayload("Owner", 42)).toEqual({ OwnerId: 42 });
    expect(PersonFieldService.formatPersonFieldPayload("Owner", null)).toEqual({ OwnerId: null });
    expect(() => PersonFieldService.formatPersonFieldPayload("Owner", -1)).toThrow();
    expect(
      PersonFieldService.formatMultiPersonFieldPayload("Reviewers", [{ Id: 1, Title: "A", Email: "", LoginName: "" }, 1, 5])
    ).toEqual({ ReviewersId: { results: [1, 5] } });
    expect(PersonFieldService.formatMultiPersonFieldPayload("Reviewers", [], "flat")).toEqual({
      ReviewersId: []
    });
  });

  it("extracts expanded single and multi-person values", () => {
    const item = {
      Owner: { Id: 7, Title: "Jane Doe", EMail: "jane@contoso.com" },
      Reviewers: { results: [{ Id: 9, Title: "Sam", Name: "i:0#.f|membership|sam@contoso.com" }] }
    };
    expect(PersonFieldService.extractPersonField(item, "Owner")).toEqual({
      id: 7,
      name: "Jane Doe",
      email: "jane@contoso.com",
      loginName: "jane@contoso.com"
    });
    expect(PersonFieldService.extractMultiPersonField(item, "Reviewers")).toEqual([
      {
        id: 9,
        name: "Sam",
        email: "sam@contoso.com",
        loginName: "i:0#.f|membership|sam@contoso.com"
      }
    ]);
  });

  it("deduplicates concurrent resolveUser calls and caches per site", async () => {
    const post = jest.fn().mockResolvedValue(
      mockResponse(
        200,
        JSON.stringify({ Id: 101, Title: "Alice", Email: "alice@contoso.com", LoginName: "alice@contoso.com" })
      )
    );
    const fakeClient = { post } as unknown as SPHttpClient;

    const [u1, u2] = await Promise.all([
      PersonFieldService.resolveUser(fakeClient, "https://contoso.sharepoint.com/sites/a", "alice@contoso.com"),
      PersonFieldService.resolveUser(fakeClient, "https://contoso.sharepoint.com/sites/a", "alice@contoso.com")
    ]);

    expect(u1.Id).toBe(101);
    expect(u2.Id).toBe(101);
    expect(post).toHaveBeenCalledTimes(1);
  });
});

describe("SharePointListService pagination and updates", () => {
  it("follows continuation links across multiple pages", async () => {
    const get = jest
      .fn()
      .mockResolvedValueOnce(
        mockResponse(
          200,
          JSON.stringify({
            value: [{ Id: 1 }, { Id: 2 }],
            "@odata.nextLink": "https://contoso.sharepoint.com/sites/a/_api/next-page"
          })
        )
      )
      .mockResolvedValueOnce(
        mockResponse(200, JSON.stringify({ value: [{ Id: 3 }] }))
      );

    const svc = new SharePointListService();
    const items = await svc.getAllItems(
      { get } as unknown as SPHttpClient,
      "https://contoso.sharepoint.com/sites/a",
      "Tasks",
      { top: 2 }
    );

    expect(items).toEqual([{ Id: 1 }, { Id: 2 }, { Id: 3 }]);
    expect(get).toHaveBeenCalledTimes(2);
  });

  it("validates HTTP 204 on updateItem", async () => {
    const post = jest.fn().mockResolvedValue(mockResponse(204, "", "No Content"));
    const svc = new SharePointListService();
    const ok = await svc.updateItem(
      { post } as unknown as SPHttpClient,
      "https://contoso.sharepoint.com/sites/a",
      "Tasks",
      5,
      { Title: "Updated" }
    );
    expect(ok).toBe(true);
  });
});

describe("DocumentLibraryService", () => {
  it("throws conflict error on HTTP 409 when overwrite is false (default)", async () => {
    const post = jest.fn().mockResolvedValue(mockResponse(409, "", "Conflict"));
    const svc = new DocumentLibraryService();
    const fakeFile = { name: "spec.pdf" } as File;

    await expect(
      svc.uploadFile(
        { post } as unknown as SPHttpClient,
        "https://contoso.sharepoint.com/sites/a",
        "Documents",
        fakeFile
      )
    ).rejects.toThrow(/already exists/i);
  });

  it("verifies upload and metadata update responses independently", async () => {
    const post = jest
      .fn()
      .mockResolvedValueOnce(
        mockResponse(200, JSON.stringify({ ServerRelativeUrl: "/sites/a/Shared Documents/spec.pdf" }))
      )
      .mockResolvedValueOnce(mockResponse(500, "Metadata failure", "Server Error"));

    const get = jest.fn().mockResolvedValueOnce(
      mockResponse(200, JSON.stringify({ Id: 99, "@odata.etag": "\"1\"" }))
    );

    const svc = new DocumentLibraryService();
    const fakeFile = { name: "spec.pdf" } as File;

    await expect(
      svc.uploadFile(
        { post, get } as unknown as SPHttpClient,
        "https://contoso.sharepoint.com/sites/a",
        "Shared Documents",
        fakeFile,
        { metadata: { Title: "Spec" } }
      )
    ).rejects.toThrow(/updateFileMetadata/i);
  });
});
