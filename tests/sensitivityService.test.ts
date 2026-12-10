import { describe, expect, it } from "vitest";
import { flattenSensitivityLabels } from "../src/core/sensitivityService";

describe("flattenSensitivityLabels", () => {
  it("flattens top-level and nested child sensitivity labels", () => {
    const mockCatalog = [
      { id: "id-public", name: "Public", color: "#000", children: [] },
      {
        id: "id-conf-group",
        name: "Confidential",
        color: "#000",
        children: [
          {
            id: "id-conf-internal",
            name: "Internal Only",
            color: "#000",
            children: [],
          },
          {
            id: "id-conf-all",
            name: "All Employees",
            color: "#000",
            children: [],
          },
        ],
      },
    ] as unknown as Office.SensitivityLabelDetails[];

    expect(flattenSensitivityLabels(mockCatalog)).toEqual([
      { id: "id-public", name: "Public" },
      { id: "id-conf-internal", name: "Confidential / Internal Only" },
      { id: "id-conf-all", name: "Confidential / All Employees" },
    ]);
  });
});
