# 启动后端并写入日志
$env:JAVA_HOME = "C:\Program Files\Eclipse Adoptium\jdk-17.0.18.8-hotspot"
$env:PATH = "$env:JAVA_HOME\bin;$env:PATH"

$jarPath = "D:\工作资料\agent-test\bootstrap\target\bootstrap-0.0.1-SNAPSHOT.jar"
$logFile = "D:\工作资料\agent-test\backend-startup.log"

# 启动进程，输出到日志文件
$proc = Start-Process -FilePath java -ArgumentList "-jar", $jarPath -WorkingDirectory "D:\工作资料\agent-test\bootstrap" -WindowStyle Hidden -PassThru -RedirectStandardOutput $logFile -RedirectStandardError "$logFile.err"

Write-Host "后端 PID: $($proc.Id)"
Write-Host "日志文件: $logFile"
