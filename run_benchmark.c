#include <stdio.h>
#include <stdlib.h>
#include <windows.h>

#define REPEAT 100000

volatile int sink = 0;

int linearSearch(int arr[], int n, int target, int *comparisons)
{
    int i;
    *comparisons = 0;
    for (i = 0; i < n; i++)
    {
        *comparisons = *comparisons + 1;
        if (arr[i] == target)
        {
            return i;
        }
    }
    return -1;
}

int binarySearch(int arr[], int n, int target, int *comparisons)
{
    int low = 0;
    int high = n - 1;
    int mid;
    *comparisons = 0;
    while (low <= high)
    {
        mid = (low + high) / 2;
        *comparisons = *comparisons + 1;
        if (arr[mid] == target)
        {
            return mid;
        }
        else if (arr[mid] < target)
        {
            low = mid + 1;
        }
        else
        {
            high = mid - 1;
        }
    }
    return -1;
}

int main()
{
    LARGE_INTEGER freq, t1, t2;
    QueryPerformanceFrequency(&freq);

    int sizes[] = {100, 500, 1000, 2500, 5000, 7500, 10000};
    int numSizes = sizeof(sizes) / sizeof(sizes[0]);

    FILE *f = fopen("measured_data.json", "w");
    if (!f) return 1;

    fprintf(f, "{\n  \"repetition_count\": %d,\n  \"benchmarks\": [\n", REPEAT);

    for (int s = 0; s < numSizes; s++)
    {
        int n = sizes[s];
        int *arr = (int *)malloc(n * sizeof(int));
        for (int i = 0; i < n; i++) arr[i] = i + 1;

        int target = n; // Worst case: target at end
        int linComp = 0, binComp = 0;
        linearSearch(arr, n, target, &linComp);
        binarySearch(arr, n, target, &binComp);

        // Warm up
        for (int i = 0; i < 1000; i++) {
            int c;
            sink += linearSearch(arr, n, target, &c);
        }

        // Measure Linear Search
        QueryPerformanceCounter(&t1);
        for (int i = 0; i < REPEAT; i++)
        {
            int c;
            sink += linearSearch(arr, n, target, &c);
        }
        QueryPerformanceCounter(&t2);
        double linTotalMs = (double)(t2.QuadPart - t1.QuadPart) * 1000.0 / freq.QuadPart;
        double linTimeMs = linTotalMs / REPEAT;

        // Measure Binary Search
        QueryPerformanceCounter(&t1);
        for (int i = 0; i < REPEAT; i++)
        {
            int c;
            sink += binarySearch(arr, n, target, &c);
        }
        QueryPerformanceCounter(&t2);
        double binTotalMs = (double)(t2.QuadPart - t1.QuadPart) * 1000.0 / freq.QuadPart;
        double binTimeMs = binTotalMs / REPEAT;

        fprintf(f, "    {\n");
        fprintf(f, "      \"n\": %d,\n", n);
        fprintf(f, "      \"linear_comparisons\": %d,\n", linComp);
        fprintf(f, "      \"binary_comparisons\": %d,\n", binComp);
        fprintf(f, "      \"linear_time_ms\": %.6f,\n", linTimeMs);
        fprintf(f, "      \"binary_time_ms\": %.6f\n", binTimeMs);
        fprintf(f, "    }%s\n", (s < numSizes - 1) ? "," : "");

        free(arr);
    }

    // Small N crossover analysis (1 to 64)
    int small_sizes[] = {1, 2, 4, 8, 16, 32, 64};
    int numSmall = sizeof(small_sizes) / sizeof(small_sizes[0]);
    fprintf(f, "  ],\n  \"crossover_small_n\": [\n");

    for (int s = 0; s < numSmall; s++)
    {
        int n = small_sizes[s];
        int *arr = (int *)malloc(n * sizeof(int));
        for (int i = 0; i < n; i++) arr[i] = i + 1;

        int target = n; // Worst case
        int linComp = 0, binComp = 0;
        linearSearch(arr, n, target, &linComp);
        binarySearch(arr, n, target, &binComp);

        QueryPerformanceCounter(&t1);
        for (int i = 0; i < REPEAT; i++) { int c; sink += linearSearch(arr, n, target, &c); }
        QueryPerformanceCounter(&t2);
        double linTimeMs = ((double)(t2.QuadPart - t1.QuadPart) * 1000.0 / freq.QuadPart) / REPEAT;

        QueryPerformanceCounter(&t1);
        for (int i = 0; i < REPEAT; i++) { int c; sink += binarySearch(arr, n, target, &c); }
        QueryPerformanceCounter(&t2);
        double binTimeMs = ((double)(t2.QuadPart - t1.QuadPart) * 1000.0 / freq.QuadPart) / REPEAT;

        fprintf(f, "    {\n");
        fprintf(f, "      \"n\": %d,\n", n);
        fprintf(f, "      \"linear_comparisons\": %d,\n", linComp);
        fprintf(f, "      \"binary_comparisons\": %d,\n", binComp);
        fprintf(f, "      \"linear_time_ms\": %.6f,\n", linTimeMs);
        fprintf(f, "      \"binary_time_ms\": %.6f\n", binTimeMs);
        fprintf(f, "    }%s\n", (s < numSmall - 1) ? "," : "");

        free(arr);
    }

    // Four boundary conditions for N = 1000
    int n4 = 1000;
    int *arr4 = (int *)malloc(n4 * sizeof(int));
    for (int i = 0; i < n4; i++) arr4[i] = i + 1;
    int targets4[] = {1, 500, 1000, 1001};
    const char *names4[] = {"Beginning", "Middle", "End", "Not Found"};

    fprintf(f, "  ],\n  \"test_cases_1000\": [\n");
    for (int t = 0; t < 4; t++)
    {
        int target = targets4[t];
        int linComp = 0, binComp = 0;
        linearSearch(arr4, n4, target, &linComp);
        binarySearch(arr4, n4, target, &binComp);

        QueryPerformanceCounter(&t1);
        for (int i = 0; i < REPEAT; i++) { int c; sink += linearSearch(arr4, n4, target, &c); }
        QueryPerformanceCounter(&t2);
        double linTimeMs = ((double)(t2.QuadPart - t1.QuadPart) * 1000.0 / freq.QuadPart) / REPEAT;

        QueryPerformanceCounter(&t1);
        for (int i = 0; i < REPEAT; i++) { int c; sink += binarySearch(arr4, n4, target, &c); }
        QueryPerformanceCounter(&t2);
        double binTimeMs = ((double)(t2.QuadPart - t1.QuadPart) * 1000.0 / freq.QuadPart) / REPEAT;

        fprintf(f, "    {\n");
        fprintf(f, "      \"name\": \"%s\",\n", names4[t]);
        fprintf(f, "      \"target\": %d,\n", target);
        fprintf(f, "      \"linear_comparisons\": %d,\n", linComp);
        fprintf(f, "      \"binary_comparisons\": %d,\n", binComp);
        fprintf(f, "      \"linear_time_ms\": %.6f,\n", linTimeMs);
        fprintf(f, "      \"binary_time_ms\": %.6f\n", binTimeMs);
        fprintf(f, "    }%s\n", (t < 3) ? "," : "");
    }
    fprintf(f, "  ]\n}\n");
    fclose(f);
    free(arr4);

    return 0;
}
