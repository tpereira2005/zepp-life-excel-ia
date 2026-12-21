package zepp

import (
	"io"
	"net/http"
	"strings"
	"testing"
)

type fakeTransport func(*http.Request) (*http.Response, error)

func (f fakeTransport) RoundTrip(r *http.Request) (*http.Response, error) { return f(r) }

// fakeClient answers each request, in order, with the given status and body.
func fakeClient(t *testing.T, status int, bodies ...string) (*Client, *[]string) {
	t.Helper()
	urls := &[]string{}
	c := NewClient()
	c.client.Transport = fakeTransport(func(r *http.Request) (*http.Response, error) {
		if len(*urls) >= len(bodies) {
			t.Fatalf("unexpected request: %s", r.URL)
		}
		body := bodies[len(*urls)]
		*urls = append(*urls, r.Method+" "+r.URL.Path)
		return &http.Response{StatusCode: status, Body: io.NopCloser(strings.NewReader(body)), Header: make(http.Header)}, nil
	})
	return c, urls
}

const record = `{"weightType":0,"generatedTime":1767600000,"summary":{"weight":80,"proteinRatio":20}}`

func TestExportPrimaryIdentity(t *testing.T) {
	c, urls := fakeClient(t, 200, `{"items":[`+record+`],"next":0}`)
	rows, err := c.GetAllWeights()
	if err != nil || len(rows) != 1 || rows[0].ProfileID == nil || *rows[0].ProfileID != -1 {
		t.Fatalf("invalid export: %v", err)
	}
	if !strings.Contains((*urls)[0], "/members/-1/weightRecords") {
		t.Fatalf("not primary member: %s", (*urls)[0])
	}
	if rows[0].ProteinMass != 16 {
		t.Fatalf("protein mass: %v", rows[0].ProteinMass)
	}
}

func TestExportFollowsPagesAndSkipsBrokenRecords(t *testing.T) {
	broken := strings.Replace(record, `"weightType":0`, `"weightType":3`, 1)
	c, urls := fakeClient(t, 200, `{"items":[`+record+`,`+broken+`],"next":1767500000}`, `{"items":[`+record+`],"next":0}`)
	rows, err := c.GetAllWeights()
	if err != nil || len(rows) != 2 || len(*urls) != 2 {
		t.Fatalf("rows %d, requests %d, error %v", len(rows), len(*urls), err)
	}
}

func TestRejectStalledPagination(t *testing.T) {
	c, _ := fakeClient(t, 200, `{"items":[`+record+`],"next":99999999999}`)
	if _, err := c.GetAllWeights(); err == nil {
		t.Fatal("stalled pagination must be an error, not a partial export")
	}
}

func TestRejectHTTPFailure(t *testing.T) {
	c, _ := fakeClient(t, 401, `{}`)
	if _, err := c.GetAllWeights(); err == nil {
		t.Fatal("HTTP failure must not become an empty success")
	}
}

func TestExpiredTokenIsRejected(t *testing.T) {
	c, _ := fakeClient(t, 401, `{}`)
	if err := c.LoginWithToken("user:expired"); err == nil {
		t.Fatal("expired token must be rejected")
	}
	c, urls := fakeClient(t, 200, `{"data":{"list":[]}}`)
	if err := c.LoginWithToken("user:valid"); err != nil || c.Token() != "user:valid" || len(*urls) != 1 {
		t.Fatalf("valid token: %v", err)
	}
}
