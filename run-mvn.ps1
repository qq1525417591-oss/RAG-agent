$ErrorActionPreference = "Continue"
$mvnCmd = "D:\work\agent-test\mvnw.cmd"
$projectDir = "D:\work\agent-test"
try {
    $result = & $mvnCmd install -DskipTests -q
    $exit = $LASTEXITCODE
    Write-Host "Maven exit code: $exit"
    if (Test-Path "$projectDir\bootstrap\target\bootstrap-0.0.1-SNAPSHOT.jar") {
        $jar = Get-Item "$projectDir\bootstrap\target\bootstrap-0.0.1-SNAPSHOT.jar"
        Write-Host ("JAR built: " + $jar.Length + " bytes")
    } else {
        Write-Host "JAR not found"
    }
} catch {
    Write-Host ("Error: " + $_)
}
