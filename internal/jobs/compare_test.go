package jobs

import (
	"context"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"officeroutines/internal/data"
)

func TestCompareRejectsAmbiguousOrInexactBalances(t *testing.T) {
	for _, test := range []struct {
		name      string
		orders    string
		shipments string
		want      string
	}{
		{
			name:      "duplicate master key",
			orders:    "id,qty\n001,1\n001,2\n",
			shipments: "id,qty\n001,1\n",
			want:      "duplicate master key",
		},
		{
			name:      "too large for an exact Excel cell",
			orders:    "id,qty\n001,1\n",
			shipments: "id,qty\n001,999999999999999\n001,1\n",
			want:      "exact worksheet integer range",
		},
	} {
		t.Run(test.name, func(t *testing.T) {
			dir := t.TempDir()
			for name, content := range map[string]string{
				"orders.csv": test.orders, "shipments.csv": test.shipments,
			} {
				if err := os.WriteFile(filepath.Join(dir, name), []byte(content), 0o600); err != nil {
					t.Fatal(err)
				}
			}
			_, err := compare(context.Background(), &data.Reader{}, dir, Comparison{
				Master:    Source{InputTable: InputTable{File: "orders.csv"}, Key: "id", Quantity: "qty"},
				Shipments: []Source{{InputTable: InputTable{File: "shipments.csv"}, Key: "id", Quantity: "qty"}},
			})
			if err == nil || !strings.Contains(err.Error(), test.want) {
				t.Fatalf("expected %q, got %v", test.want, err)
			}
		})
	}
}
