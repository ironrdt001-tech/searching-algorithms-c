#include <stdio.h>
#include <stdlib.h>
#include <time.h>

#define REPEAT 10000

int linearSearch(int arr[], int n, int target, int *comparisons);
int binarySearch(int arr[], int n, int target, int *comparisons);
void fillArray(int arr[], int n);
void printLine();

void fillArray(int arr[], int n)
{
    int i;
    for (i = 0; i < n; i++)
    {
        arr[i] = i + 1;
    }
}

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

void printLine()
{
    printf("------------------------------------------\n");
}

int main()
{
    int choice;
    int n;
    int target;
    int result;
    int comparisons;
    int i;
    double timeTaken;
    clock_t start, end;

    printf("\n===== SEARCHING ALGORITHM ANALYSIS =====\n\n");

    while (1)
    {
        printf("1. Linear Search\n");
        printf("2. Binary Search\n");
        printf("3. Compare Both Algorithms\n");
        printf("4. Exit\n\n");
        printf("Enter choice: ");
        scanf("%d", &choice);

        if (choice == 4)
        {
            printf("\nExiting program. Goodbye!\n");
            break;
        }

        if (choice < 1 || choice > 4)
        {
            printf("Invalid choice. Please try again.\n\n");
            continue;
        }

        printf("Enter array size: ");
        scanf("%d", &n);

        if (n <= 0)
        {
            printf("Array size must be greater than 0. Try again.\n\n");
            continue;
        }

        int *arr = (int *)malloc(n * sizeof(int));
        if (arr == NULL)
        {
            printf("Memory allocation failed.\n");
            break;
        }
        fillArray(arr, n);

        printf("Enter element to search: ");
        scanf("%d", &target);

        printf("\nSearching...\n\n");

        if (choice == 1)
        {
            result = linearSearch(arr, n, target, &comparisons);

            start = clock();
            for (i = 0; i < REPEAT; i++)
            {
                int tempComp;
                linearSearch(arr, n, target, &tempComp);
            }
            end = clock();
            timeTaken = ((double)(end - start) / CLOCKS_PER_SEC) * 1000.0 / REPEAT;

            if (result == -1)
            {
                printf("Element %d not found in the array.\n\n", target);
            }
            else
            {
                printf("Element found at index: %d\n\n", result);
            }

            printf("%-20s %-15s %-15s\n", "Algorithm", "Comparisons", "Time (ms)");
            printLine();
            printf("%-20s %-15d %-15.4f\n", "Linear Search", comparisons, timeTaken);
            printLine();
        }
        else if (choice == 2)
        {
            result = binarySearch(arr, n, target, &comparisons);

            start = clock();
            for (i = 0; i < REPEAT; i++)
            {
                int tempComp;
                binarySearch(arr, n, target, &tempComp);
            }
            end = clock();
            timeTaken = ((double)(end - start) / CLOCKS_PER_SEC) * 1000.0 / REPEAT;

            if (result == -1)
            {
                printf("Element %d not found in the array.\n\n", target);
            }
            else
            {
                printf("Element found at index: %d\n\n", result);
            }

            printf("%-20s %-15s %-15s\n", "Algorithm", "Comparisons", "Time (ms)");
            printLine();
            printf("%-20s %-15d %-15.4f\n", "Binary Search", comparisons, timeTaken);
            printLine();
        }
        else if (choice == 3)
        {
            int linearComp, binaryComp;
            int linearResult, binaryResult;
            double linearTime, binaryTime;

            linearResult = linearSearch(arr, n, target, &linearComp);

            start = clock();
            for (i = 0; i < REPEAT; i++)
            {
                int tempComp;
                linearSearch(arr, n, target, &tempComp);
            }
            end = clock();
            linearTime = ((double)(end - start) / CLOCKS_PER_SEC) * 1000.0 / REPEAT;

            binaryResult = binarySearch(arr, n, target, &binaryComp);

            start = clock();
            for (i = 0; i < REPEAT; i++)
            {
                int tempComp;
                binarySearch(arr, n, target, &tempComp);
            }
            end = clock();
            binaryTime = ((double)(end - start) / CLOCKS_PER_SEC) * 1000.0 / REPEAT;

            if (linearResult == -1)
            {
                printf("Element %d was NOT found in the array.\n\n", target);
            }
            else
            {
                printf("Element found at index: %d\n\n", linearResult);
            }

            printf("%-20s %-15s %-15s\n", "Algorithm", "Comparisons", "Time (ms)");
            printLine();
            printf("%-20s %-15d %-15.4f\n", "Linear Search", linearComp, linearTime);
            printf("%-20s %-15d %-15.4f\n", "Binary Search", binaryComp, binaryTime);
            printLine();
        }

        printf("\nComparison complete.\n\n");
        printLine();
        printf("\n");

        free(arr);
    }

    return 0;
}
