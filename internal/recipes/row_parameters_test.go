package recipes

import (
	"strings"
	"testing"
)

func TestRowParameterBindsEditsAndSumsWithoutChangingTheRecording(t *testing.T) {
	recipe, err := Decode(strings.NewReader(`{"version":1,"table":"Stock","key":"SKU",
		"changes":[{"row":"007","column":"Jan","parameter":"new_jan"}],
		"row_parameters":[{"name":"sku","table":"Stock","key_column":"SKU","key":"007"}],
		"sums":[
			{"row_source":{"table":"stock","key_column":"SKU","key":"007","columns":["Jan","Feb","Mar"]},"destination":{"name":"QuarterTotal"}},
			{"row_source":{"table":"Stock","key_column":"SKU","key":"007","columns":["Jan"]},"destination":{"name":"JanTotal"}},
			{"row_source":{"table":"Stock","key_column":"SKU","key":"fixed","columns":["Jan"]},"destination":{"name":"FixedTotal"}}
		]}`))
	if err != nil {
		t.Fatal(err)
	}
	for _, sku := range []string{"019", "030"} {
		patch, err := recipe.Bind(map[string]any{"sku": sku, "new_jan": float64(19)})
		if err != nil || len(patch.Rows) != 1 || patch.Rows[0][0] != sku || patch.Rows[0][1] != float64(19) ||
			patch.Sums[0].RowSource.Key != sku || patch.Sums[1].RowSource.Key != sku || patch.Sums[2].RowSource.Key != "fixed" {
			t.Fatalf("run with SKU %q bound different rows: %+v, %v", sku, patch, err)
		}
	}
	if string(recipe.Changes[0].Row) != `"007"` || recipe.Sums[0].RowSource.Key != "007" || recipe.RowParameters[0].Key != "007" {
		t.Fatalf("binding changed the recorded row: %+v", recipe)
	}
	for _, test := range []struct {
		name, message string
		parameters    map[string]any
	}{
		{"missing", `missing recipe parameter "sku"`, map[string]any{"new_jan": 19.0}},
		{"number-is-not-text", "needs a nonblank text key", map[string]any{"sku": 19.0, "new_jan": 19.0}},
		{"clear-is-not-a-key", "needs a nonblank text key", map[string]any{"sku": nil, "new_jan": 19.0}},
		{"same-target", "to the same key", map[string]any{"sku": "fixed", "new_jan": 19.0}},
	} {
		t.Run(test.name, func(t *testing.T) {
			if _, err := recipe.Bind(test.parameters); err == nil || !strings.Contains(err.Error(), test.message) {
				t.Fatalf("unexpected parameter outcome: %v", err)
			}
		})
	}
	recipe.RowParameters[0].Key = "unknown-recording-key"
	if err := recipe.Validate(); err == nil || !strings.Contains(err.Error(), "does not point to a recorded edit or SUM row") {
		t.Fatalf("the recipe accepted a row parameter that targets no step: %v", err)
	}
}
