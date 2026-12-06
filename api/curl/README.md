# deleminAPI with curl

```bash
export DELEMIN_KEY=dlm_…
H="Authorization: Bearer $DELEMIN_KEY"

# Look up a company by CVR number or by name
curl -H "$H" "https://delemin.com/api/v1/lookup?cvr=24256790"
curl -H "$H" -G "https://delemin.com/api/v1/lookup" --data-urlencode "q=Copenhagen Atomics"

# One company, its statements over several years
curl -H "$H" "https://delemin.com/api/v1/companies/24256790"
curl -H "$H" "https://delemin.com/api/v1/companies/24256790/financials"

# Ask in plain Danish – the answer comes from the same engine as deleminASK on the site
# (POST only, with a JSON body – a GET answers 405)
curl -H "$H" -H "content-type: application/json" -X POST "https://delemin.com/api/v1/ask" -d '{"question": "top 10 medtech efter bruttofortjeneste"}'
```

Every response carries the header `x-delemin-credits` (credits used; also as `x-delemin-kreditter` for older clients). The full list of operations is in the
OpenAPI file: https://delemin.com/api/v1/openapi.json
