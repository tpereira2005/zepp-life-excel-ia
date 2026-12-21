package xiaomi

import (
	"bytes"
	"crypto/md5"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/http/cookiejar"
	"net/url"
	"strings"
	"time"

	"github.com/AlexxIT/SmartScaleConnect/pkg/core"
)

// Client only knows the Xiaomi OAuth2 login used by Zepp Life.
type Client struct {
	client *http.Client
}

func NewClient() *Client {
	return &Client{client: &http.Client{Timeout: time.Minute}}
}

type loginResponse1 struct {
	//ServiceParam   string      `json:"serviceParam"`
	Qs string `json:"qs"`
	//Code           int         `json:"code"`
	//Description    string      `json:"description"`
	//SecurityStatus int         `json:"securityStatus"`
	Sign string `json:"_sign"`
	Sid  string `json:"sid"`
	//Result         string      `json:"result"`
	//CaptchaUrl     interface{} `json:"captchaUrl"`
	Callback string `json:"callback"`
	//Location       string      `json:"location"`
	//Pwd            int         `json:"pwd"`
	//Child          int         `json:"child"`
	//Desc           string      `json:"desc"`
}

type loginResponse2 struct {
	//Qs             string      `json:"qs"`
	Ssecurity      []byte `json:"ssecurity"`
	Code           int    `json:"code"`
	PassToken      string `json:"passToken"`
	Description    string `json:"description"`
	SecurityStatus int    `json:"securityStatus"`
	//Nonce          int64       `json:"nonce"`
	UserId int64 `json:"userId"`
	//CUserId        string      `json:"cUserId"`
	//Result         string      `json:"result"`
	//Psecurity      string      `json:"psecurity"`
	CaptchaUrl      interface{} `json:"captchaUrl"`
	NotificationURL string      `json:"notificationUrl"`
	Location        string      `json:"location"`
	//Pwd            int         `json:"pwd"`
	//Child          int         `json:"child"`
	Desc string `json:"desc"`
}

func (c *Client) serviceLogin2(res1 *loginResponse1, username, password string) (*loginResponse2, error) {
	hash := fmt.Sprintf("%X", md5.Sum([]byte(password)))

	form := url.Values{
		"_json":    {"true"},
		"hash":     {hash},
		"sid":      {res1.Sid},
		"callback": {res1.Callback},
		"_sign":    {res1.Sign},
		"qs":       {res1.Qs},
		"user":     {username},
	}

	req, err := http.NewRequest(
		"POST", "https://account.xiaomi.com/pass/serviceLoginAuth2", strings.NewReader(form.Encode()),
	)
	if err != nil {
		return nil, err
	}

	req.Header.Set("Cookie", "deviceId="+core.RandString(16, 62))
	req.Header.Set("Content-Type", "application/x-www-form-urlencoded")

	res, err := c.client.Do(req)
	if err != nil {
		return nil, err
	}

	body, err := readLoginResponse(res)
	if err != nil {
		return nil, err
	}

	var res2 loginResponse2
	if err = json.Unmarshal(body, &res2); err != nil {
		return nil, err
	}
	if res2.Location == "" {
		switch {
		case res2.NotificationURL != "":
			return nil, fmt.Errorf("XIAOMI_VERIFICATION_URL=%s", res2.NotificationURL)
		case res2.CaptchaUrl != nil:
			return nil, fmt.Errorf("Xiaomi exige um CAPTCHA (codigo %d); inicie sessao em account.xiaomi.com e tente novamente", res2.Code)
		case res2.Code == 70016:
			return nil, errors.New("a Xiaomi rejeitou a conta ou palavra-passe (codigo 70016); confirme que esta e uma Conta Xiaomi, nao apenas um login Google/Apple/Zepp")
		default:
			message := res2.Description
			if message == "" {
				message = res2.Desc
			}
			return nil, fmt.Errorf("autenticacao Xiaomi falhou (codigo %d, estado de seguranca %d): %s", res2.Code, res2.SecurityStatus, message)
		}
	}

	return &res2, nil
}

func (c *Client) OAuth2(params, username, password string) (string, error) {
	res1, err := c.oauth2Authorize(params)
	if err != nil {
		return "", err
	}

	res2, err := c.serviceLogin2(res1, username, password)
	if err != nil {
		return "", err
	}

	jar, _ := cookiejar.New(nil)
	client := &http.Client{
		Timeout: time.Minute,
		Jar:     jar, // important to support cookies
		CheckRedirect: func(req *http.Request, via []*http.Request) error {
			if len(via) == 2 {
				return http.ErrUseLastResponse
			}
			return nil
		},
	}

	res, err := client.Get(res2.Location)
	if err != nil {
		return "", err
	}
	defer res.Body.Close()

	location := res.Header.Get("Location")
	_, code, _ := strings.Cut(location, "=")

	return code, nil
}

func (c *Client) oauth2Authorize(params string) (*loginResponse1, error) {
	res, err := c.client.Get("https://account.xiaomi.com/oauth2/authorize?" + params)
	if err != nil {
		return nil, err
	}

	body, err := readLoginResponse(res)
	if err != nil {
		return nil, err
	}

	var json1 struct {
		Data struct {
			OauthLoginUrl string `json:"oauthLoginUrl"`
		} `json:"data"`
	}

	if err = json.Unmarshal(body, &json1); err != nil {
		return nil, err
	}
	if json1.Data.OauthLoginUrl == "" {
		return nil, errors.New("a Xiaomi nao devolveu o endereco de autenticacao OAuth")
	}

	res, err = c.client.Get(json1.Data.OauthLoginUrl)
	if err != nil {
		return nil, err
	}

	body, err = readLoginResponse(res)
	if err != nil {
		return nil, err
	}

	var res1 loginResponse1
	if err = json.Unmarshal(body, &res1); err != nil {
		return nil, err
	}

	return &res1, nil
}

const loginPrefix = "&&&START&&&"

func readLoginResponse(res *http.Response) ([]byte, error) {
	defer res.Body.Close()

	body, err := io.ReadAll(res.Body)
	if err != nil {
		return nil, err
	}

	if !bytes.HasPrefix(body, []byte(loginPrefix)) {
		return nil, errors.New("xiaomi: wrong loginPrefix")
	}

	return body[len(loginPrefix):], nil
}
