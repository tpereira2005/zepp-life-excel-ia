package zepp

import (
	"encoding/json"
	"errors"
	"fmt"
	"net/http"
	"strings"
	"time"

	"github.com/AlexxIT/SmartScaleConnect/pkg/core"
)

const (
	apiURL        = "https://api-mifit.zepp.com"
	ownerID int64 = -1 // member id of the account owner
)

type Client struct {
	client *http.Client

	appToken string // for auth
	userID   string // for some requests
}

func NewClient() *Client {
	return &Client{
		client: &http.Client{Timeout: time.Minute},
	}
}

// GetAllWeights returns every weight record of the account owner, newest first.
func (c *Client) GetAllWeights() ([]*core.Weight, error) {
	var weights []*core.Weight

	for ts := time.Now().Unix(); ts > 0; {
		items, next, err := c.getPage(ts)
		if err != nil {
			return nil, err
		}

		for _, record := range items {
			// don't know what it means, but WeightType=3 has broken weight values
			if record.WeightType != 0 {
				continue
			}
			weights = append(weights, record.toWeight())
		}

		if next >= ts {
			return nil, errors.New("zepp: pagination did not advance")
		}
		ts = next
	}

	return weights, nil
}

func (c *Client) getPage(ts int64) ([]Record, int64, error) {
	// 200 is maximum
	url := fmt.Sprintf("%s/users/%s/members/%d/weightRecords?limit=200&toTime=%d", apiURL, c.userID, ownerID, ts)

	req, err := http.NewRequest("GET", url, nil)
	if err != nil {
		return nil, 0, err
	}

	req.Header.Add("apptoken", c.appToken)

	res, err := c.client.Do(req)
	if err != nil {
		return nil, 0, err
	}
	defer res.Body.Close()

	if res.StatusCode != http.StatusOK {
		return nil, 0, fmt.Errorf("zepp: HTTP %d", res.StatusCode)
	}

	var page struct {
		Items []Record `json:"items"`
		Next  int64    `json:"next"`
	}
	if err = json.NewDecoder(res.Body).Decode(&page); err != nil {
		return nil, 0, err
	}

	return page.Items, page.Next, nil
}

func (r *Record) toWeight() *core.Weight {
	profileID := ownerID
	s := r.Summary

	return &core.Weight{
		Date:      time.Unix(r.GeneratedTime, 0),
		Weight:    s.Weight,
		BMI:       s.BMI,
		BodyFat:   s.FatRate,
		BodyWater: s.BodyWaterRate,
		BoneMass:  s.BoneMass,

		MuscleMass:     s.MuscleRate, // don't know why the name is rate?!
		MetabolicAge:   s.MuscleAge,
		PhysiqueRating: s.BodyStyle,
		ProteinMass:    s.Weight * s.ProteinRatio / 100,
		ProteinRatio:   s.ProteinRatio,
		VisceralFat:    int(s.VisceralFat),

		BasalMetabolism:  int(s.Metabolism),
		BodyScore:        s.BodyScore,
		Height:           s.Height,
		StandBodyWeight:  s.StandBodyWeight,
		Impedance:        s.Impedance,
		EncryptImpedance: s.EncryptImpedance,

		Source:    r.DeviceId,
		ProfileID: &profileID,
	}
}

// checkToken confirms that the token is still accepted, before asking for the weight records.
func (c *Client) checkToken() error {
	req, err := http.NewRequest(
		"POST", apiURL+"/huami.health.scale.familymember.get.json", strings.NewReader("fuid=all&userid="+c.userID),
	)
	if err != nil {
		return err
	}

	req.Header.Add("apptoken", c.appToken)
	req.Header.Add("Content-Type", "application/x-www-form-urlencoded")

	res, err := c.client.Do(req)
	if err != nil {
		return err
	}
	defer res.Body.Close()

	if res.StatusCode != http.StatusOK {
		return errors.New("zepp: " + res.Status)
	}
	if !json.NewDecoder(res.Body).More() {
		return errors.New("zepp: empty response")
	}

	return nil
}

type Record struct {
	DataSource    int    `json:"dataSource"`    // 1 = WEIGHT
	DeviceId      string `json:"deviceId"`      // uppercase mac without colons
	DeviceSource  int    `json:"deviceSource"`  // 102
	GeneratedTime int64  `json:"generatedTime"` // unix
	MemberId      string `json:"memberId"`      // -1 for main user
	UserId        string `json:"userId"`
	WeightType    int    `json:"weightType"` // 0 - add, 1 - change or delete?

	Summary RecordSummary `json:"summary"`
}

type RecordSummary struct {
	Weight           float32 `json:"weight"`
	Height           float32 `json:"height,omitempty"`
	BMI              float32 `json:"bmi,omitempty"`
	FatRate          float32 `json:"fatRate,omitempty"`
	BodyWaterRate    float32 `json:"bodyWaterRate,omitempty"`
	BoneMass         float32 `json:"boneMass,omitempty"`
	Metabolism       float32 `json:"metabolism,omitempty"`
	MuscleRate       float32 `json:"muscleRate,omitempty"`
	MuscleAge        int     `json:"muscleAge,omitempty"`
	ProteinRatio     float32 `json:"proteinRatio,omitempty"`
	StandBodyWeight  float32 `json:"standBodyWeight,omitempty"`
	VisceralFat      float32 `json:"visceralFat,omitempty"`
	Impedance        int     `json:"impedance,omitempty"`
	EncryptImpedance string  `json:"encryptImpedance,omitempty"`
	BodyScore        int     `json:"bodyScore,omitempty"`
	BodyStyle        int     `json:"bodyStyle,omitempty"`
	DeviceType       int     `json:"deviceType"` // 1 - WEIGHT
	Source           int     `json:"source"`     // 1 - without Age, BodyBalanceScore, OneFootMeasureTime, SyncHealth

	//Age                int `json:"age,omitempty"`
	//BodyBalanceScore   int     `json:"bodyBalanceScore"`
	//OneFootMeasureTime float32 `json:"oneFootMeasureTime"`
	//SyncHealth         int     `json:"syncHealth"` // 1 - ???
}
