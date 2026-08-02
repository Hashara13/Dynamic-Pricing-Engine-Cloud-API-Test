import requests
import time
import pandas as pd
from datetime import datetime

API_URL = "https://parking-pricing-func-fpagcrgfdncnerb4.eastasia-01.azurewebsites.net/api/pricingEngine"

params = {
    "model": "transformer",
    "save": "0"
}

TOTAL_REQUESTS = 300
measurements = []

print(f"Starting {TOTAL_REQUESTS}-request sequential API test...")

# Record the starting time of the complete test
overall_test_start = time.perf_counter()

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
            "payload_mb": len(response.content) / (1024 * 1024),
            "error": None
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


# Total duration of complete API test
total_test_duration = (
    time.perf_counter() - overall_test_start
)


# Convert results to DataFrame
df = pd.DataFrame(measurements)

successful = df[df["success"] == True].copy()

failed = df[df["success"] == False].copy()

# Successful requests excluding first request
successful_after_first = successful[
    successful["request_no"] != 1
]


# Reliability metrics
successful_requests = int(df["success"].sum())

failed_requests = int((~df["success"]).sum())

success_rate = (
    successful_requests / len(df)
) * 100

error_rate = (
    failed_requests / len(df)
) * 100


# Sequential throughput
throughput = (
    successful_requests / total_test_duration
)


# First request latency
first_request_latency = df.loc[
    df["request_no"] == 1,
    "latency_ms"
].iloc[0]


# Calculate summary metrics
summary = pd.DataFrame({
    "Metric": [
        "Model tested",
        "Test type",
        "Total requests",
        "Successful requests",
        "Failed requests",
        "Success rate (%)",
        "Error rate (%)",
        "Total test duration (seconds)",
        "Sequential throughput (requests/second)",
        "First request latency (ms)",
        "Mean subsequent latency (ms)",
        "Median subsequent latency (ms)",
        "Overall mean latency (ms)",
        "Overall median latency P50 (ms)",
        "P90 latency (ms)",
        "P95 latency (ms)",
        "P99 latency (ms)",
        "Minimum latency (ms)",
        "Maximum latency (ms)",
        "Latency standard deviation (ms)",
        "Mean payload size (MB)",
        "Total downloaded payload (MB)",
        "Test timestamp"
    ],

    "Value": [
        params["model"],
        "Sequential 300-request API test",
        len(df),
        successful_requests,
        failed_requests,
        success_rate,
        error_rate,
        total_test_duration,
        throughput,
        first_request_latency,
        successful_after_first["latency_ms"].mean(),
        successful_after_first["latency_ms"].median(),
        successful["latency_ms"].mean(),
        successful["latency_ms"].median(),
        successful["latency_ms"].quantile(0.90),
        successful["latency_ms"].quantile(0.95),
        successful["latency_ms"].quantile(0.99),
        successful["latency_ms"].min(),
        successful["latency_ms"].max(),
        successful["latency_ms"].std(),
        successful["payload_mb"].mean(),
        successful["payload_mb"].sum(),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ]
})


# Status-code summary
status_code_summary = (
    df["status_code"]
    .fillna("Request Failed")
    .value_counts()
    .reset_index()
)

status_code_summary.columns = [
    "Status Code",
    "Request Count"
]


# Generate unique output filename
filename = datetime.now().strftime(
    "transformer_cloud_api_performance_%Y%m%d_%H%M%S.xlsx"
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

    status_code_summary.to_excel(
        writer,
        sheet_name="Status Codes",
        index=False
    )


print("\nTEST COMPLETED")

print("\nPERFORMANCE SUMMARY")
print(summary.to_string(index=False))

print("\nSTATUS CODE SUMMARY")
print(status_code_summary.to_string(index=False))

print("\nResults saved to:")
print(filename)