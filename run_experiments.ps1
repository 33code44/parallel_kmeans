# K-Means MPI 实验脚本
$ErrorActionPreference = "Stop"

$exeDir = "D:\Reading Notes\parallel-kmeans-main"
$serialExe = "$exeDir\kmeans_serial.exe"
$mpiExe = "$exeDir\kmeans_mpi.exe"
$mpiexec = "D:\MPI\Bin\mpiexec.exe"
$resultsDir = "$exeDir\results"

# 实验参数
$K = 8
$d = 16
$maxIter = 20
$seed = 42
$runs = 5
$NValues = @(100000, 500000, 1000000, 2000000)
$PValues = @(1, 2, 4, 8)

$csvFile = "$resultsDir\experiment_results.csv"

# 写 CSV 头
"N,d,K,max_iter,runs,seed,P,serial_time_mean,serial_time_std,mpi_time_mean,mpi_time_std,speedup,efficiency,cost" | Out-File -FilePath $csvFile -Encoding utf8

function Get-Stats($times) {
    $n = $times.Count
    $mean = ($times | Measure-Object -Average).Average
    $variance = 0
    foreach ($t in $times) {
        $variance += [Math]::Pow($t - $mean, 2)
    }
    $std = [Math]::Sqrt($variance / $n)
    return @{ Mean = $mean; Std = $std }
}

foreach ($N in $NValues) {
    Write-Host ""
    Write-Host ("=" * 50)
    Write-Host "Running experiments for N=$N (runs=$runs)"
    Write-Host ("=" * 50)

    # Serial runs
    Write-Host "  [Serial] N=$N ..."
    $serialTimes = @()
    for ($r = 1; $r -le $runs; $r++) {
        $output = & $serialExe $N $d $K $maxIter $seed 2>&1
        $match = [regex]::Match($output, 'time_ms=([0-9.]+)')
        if ($match.Success) {
            $time = [double]$match.Groups[1].Value
            $serialTimes += $time
            Write-Host "    Run $r`: $time ms"
        }
    }
    $serialStats = Get-Stats $serialTimes
    Write-Host "    Serial mean: $($serialStats.Mean) ms, std: $($serialStats.Std) ms"

    # MPI runs
    foreach ($P in $PValues) {
        Write-Host "  [MPI] P=$P N=$N ..."
        $mpiTimes = @()
        for ($r = 1; $r -le $runs; $r++) {
            $output = & $mpiexec -np $P $mpiExe $N $d $K $maxIter $seed 2>&1
            $match = [regex]::Match($output, 'time_ms=([0-9.]+)')
            if ($match.Success) {
                $time = [double]$match.Groups[1].Value
                $mpiTimes += $time
                Write-Host "    Run $r`: $time ms"
            }
        }
        $mpiStats = Get-Stats $mpiTimes

        # 计算指标
        $speedup = [Math]::Round($serialStats.Mean / $mpiStats.Mean, 4)
        $efficiency = [Math]::Round($speedup / $P, 4)
        $cost = [Math]::Round($mpiStats.Mean * $P, 4)

        Write-Host "    MPI mean: $($mpiStats.Mean) ms, std: $($mpiStats.Std) ms | Speedup: $speedup | Efficiency: $efficiency"

        # 写 CSV
        "$N,$d,$K,$maxIter,$runs,$seed,$P,$([Math]::Round($serialStats.Mean, 4)),$([Math]::Round($serialStats.Std, 4)),$([Math]::Round($mpiStats.Mean, 4)),$([Math]::Round($mpiStats.Std, 4)),$speedup,$efficiency,$cost" | Out-File -FilePath $csvFile -Append -Encoding utf8
    }
}

Write-Host ""
Write-Host ("=" * 50)
Write-Host "All experiments completed."
Write-Host "Results saved to: $csvFile"
Write-Host ("=" * 50)
