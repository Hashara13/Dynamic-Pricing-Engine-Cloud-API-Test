import requests
import time
import pandas as pd
from datetime import datetime

API_URL = "https://parking-pricing-func-fpagcrgfdncnerb4.eastasia-01.azurewebsites.net/api/pricingEngine"

params = {
    "model": "transformer",
    "save": "0"
}

TOTAL_REQUESTS = 30
measurements = []

print(f"Starting {TOTAL_REQUESTS}-request sequential API test...")

for i in range(TOTAL_REQUESTS):

    start = time.perf_counter()

    try:
        response = requests.get(
            API_URL,
            params=params,
            timeout=60
        )

        latency_ms = (
            time.perf_counter() - start
        ) * 1000

        measurements.append({
            "request_no": i + 1,
            "latency_ms": latency_ms,
            "latency_sec": latency_ms / 1000,
            "status_code": response.status_code,
            "success": response.status_code == 200,
            "payload_bytes": len(response.content),
            "payload_mb": len(response.content) / (1024 * 1024)
        })

        print(
            f"Request {i + 1}/{TOTAL_REQUESTS}: "
            f"{latency_ms / 1000:.2f} s | "
            f"Status {response.status_code}"
        )

    except Exception as e:

        latency_ms = (
            time.perf_counter() - start
        ) * 1000

        measurements.append({
            "request_no": i + 1,
            "latency_ms": latency_ms,
            "latency_sec": latency_ms / 1000,
            "status_code": None,
            "success": False,
            "payload_bytes": 0,
            "payload_mb": 0,
            "error": str(e)
        })

        print(
            f"Request {i + 1}/{TOTAL_REQUESTS}: FAILED"
        )

    time.sleep(0.5)


# Convert results to DataFrame
df = pd.DataFrame(measurements)

successful = df[df["success"] == True]


# Calculate summary metrics
summary = pd.DataFrame({
    "Metric": [
        "Model tested",
        "Total requests",
        "Successful requests",
        "Failed requests",
        "Success rate (%)",
        "First request latency (ms)",
        "Mean subsequent latency (ms)",
        "Median subsequent latency (ms)",
        "Overall mean latency (ms)",
        "Overall median latency P50 (ms)",
        "P95 latency (ms)",
        "Minimum latency (ms)",
        "Maximum latency (ms)",
        "Mean payload size (MB)",
        "Test timestamp"
    ],

    "Value": [
        params["model"],
        len(df),
        int(df["success"].sum()),
        int((~df["success"]).sum()),
        df["success"].mean() * 100,
        df.iloc[0]["latency_ms"],
        df.iloc[1:]["latency_ms"].mean(),
        df.iloc[1:]["latency_ms"].median(),
        successful["latency_ms"].mean(),
        successful["latency_ms"].median(),
        successful["latency_ms"].quantile(0.95),
        successful["latency_ms"].min(),
        successful["latency_ms"].max(),
        successful["payload_mb"].mean(),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ]
})


# Generate unique output filename
filename = datetime.now().strftime(
    "transformer_api_performance_%Y%m%d_%H%M%S.xlsx"
)


# Save raw and summary results
with pd.ExcelWriter(filename) as writer:

    df.to_excel(
        writer,
        sheet_name="Raw Requests",
        index=False
    )

    summary.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )


print("\nTEST COMPLETED")
print("\nPERFORMANCE SUMMARY")
print(summary)

print("\nResults saved to:")
print(filename)