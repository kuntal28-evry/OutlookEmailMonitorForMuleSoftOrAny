
# -----------------------------------------
# Outlook Email Monitor - Classifier Tests
# -----------------------------------------

Write-Host "`nStarting Classifier Tests..." -ForegroundColor Cyan

# Identify project root directory
$projectRoot = Split-Path -Parent $PSScriptRoot

# Load required modules
. (Join-Path $projectRoot "src/engine/ruleEngine.ps1")
. (Join-Path $projectRoot "src/engine/classifier.ps1")

# Load monitoring configuration
$configuration = Get-MonitoringConfiguration -ProjectRoot $projectRoot

# Prepare test scenarios
$testCases = @(

    @{
        Name = "Failure email detection"
        Email = [PSCustomObject]@{
            Subject = "CustomerSync Job Execution Failed"
            Body = "The scheduled job execution has failed."
        }
        Expected = "FAILURE"
    },

    @{
        Name = "Success email detection"
        Email = [PSCustomObject]@{
            Subject = "CustomerSync Job Completed"
            Body = "Job completed successfully."
        }
        Expected = "SUCCESS"
    },

    @{
        Name = "Unknown email detection"
        Email = [PSCustomObject]@{
            Subject = "CustomerSync Daily Update"
            Body = "The daily report is ready."
        }
        Expected = "UNKNOWN"
    },

    @{
        Name = "Conflicting success and failure conditions"
        Email = [PSCustomObject]@{
            Subject = "CustomerSync Job Update"
            Body = "Job execution failed. Job completed successfully."
        }
        Expected = "UNKNOWN"
    },

    @{
        Name = "Case-insensitive failure detection"
        Email = [PSCustomObject]@{
            Subject = "CUSTOMERSYNC JOB EXECUTION FAILED"
            Body = "JOB EXECUTION FAILED"
        }
        Expected = "FAILURE"
    },

    @{
        Name = "Empty email content"
        Email = [PSCustomObject]@{
            Subject = ""
            Body = ""
        }
        Expected = "UNKNOWN"
    }

    @{
        Name = "Negated job failure"
        Email = [PSCustomObject]@{
            Subject = "CustomerSync Job Update"
            Body = "No Job execution failed."
        }
        Expected = "UNKNOWN"
    },

    @{
        Name = "Negated database failure"
        Email = [PSCustomObject]@{
            Subject = "CustomerSync Job Update"
            Body = "No database connection failure occurred."
        }
        Expected = "UNKNOWN"
    },

    @{
        Name = "Normal failure after negation checks"
        Email = [PSCustomObject]@{
            Subject = "CustomerSync Job Execution Failed"
            Body = "The scheduled job execution has failed."
        }
        Expected = "FAILURE"
    }
    @{
        Name = "Initial failure followed by successful retry"
        Email = [PSCustomObject]@{
            Subject = "CustomerSync Job Update"
            Body = "Job failed, but retry succeeded."
        }
        Expected = "UNKNOWN"
    },


    @{
    Name = "Retry failed again"
    Email = [PSCustomObject]@{
    Subject = "CustomerSync Retry Update"
    Body = "Retry failed again. All retry attempts failed."
    }
    Expected = "FAILURE"
    },

    @{
    Name = "Recovery without final status"
    Email = [PSCustomObject]@{
    Subject = "CustomerSync Recovery Update"
    Body = "Job recovered successfully."
    }
    Expected = "UNKNOWN"
    },

    @{
    Name = "Explicit final success after initial failure"
    Email = [PSCustomObject]@{
    Subject = "CustomerSync Final Update"
    Body = "Job failed initially. Final Status: SUCCESS."
    }
    Expected = "SUCCESS"
    }

)

# Run tests
$passed = 0
$failed = 0

foreach ($test in $testCases) {

    # Select applicable rules for the configured test sender
    $applicableRules = @(
        Get-ApplicableRules `
            -SenderEmail "testdemo28111999@gmail.com" `
            -Configuration $configuration
    )

    # Execute classifier
    $result = Get-EmailClassification `
        -Email $test.Email `
        -Rules $applicableRules

    # Compare actual and expected results
    if ($result.Status -eq $test.Expected) {

        Write-Host "[PASS] $($test.Name)" -ForegroundColor Green
        $passed++
    }
    else {

        Write-Host "[FAIL] $($test.Name)" -ForegroundColor Red
        Write-Host "Expected: $($test.Expected)"
        Write-Host "Actual:   $($result.Status)"

        $failed++
    }
}

# Display summary
Write-Host "`n--------------------------------"
Write-Host "CLASSIFIER TEST SUMMARY"
Write-Host "--------------------------------"

Write-Host "Total tests : $($testCases.Count)"
Write-Host "Passed      : $passed" -ForegroundColor Green
Write-Host "Failed      : $failed" -ForegroundColor Red

if ($failed -eq 0) {
    Write-Host "`nAll classifier tests passed!" -ForegroundColor Green
}
else {
    throw "Classifier tests failed. Review the failures above."
}
