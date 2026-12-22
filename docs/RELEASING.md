# Windows 업데이트 배포

v1.2.0 이하를 쓰는 사람에게는 처음 한 번 서명된 새 설치 파일을 전달합니다. 그다음 버전부터는 앱에서 업데이트를 선택하면 Windows용 설치 파일을 내려받고 서명과 버전을 검증한 뒤 설치합니다. 기존 앱에는 이 기능이 없어 새 릴리스를 게시하는 것만으로는 전환되지 않습니다.

## 처음 한 번 준비할 항목

이미 배포에 쓴 키가 있다면 같은 키를 사용합니다. 처음 배포할 때만 저장소 밖에 [Tauri 업데이트 서명 키](https://v2.tauri.app/plugin/updater/#signing-updates)를 만들고 암호를 지정합니다.

```powershell
npm ci
npm run tauri -- signer generate -w "$HOME\.tauri\GichanExcel.key"
```

개인 키와 암호를 따로 안전하게 백업합니다. 기존 설치본은 자신이 신뢰하는 공개 키와 짝이 맞는 서명을 요구합니다. 키를 잃어버리면 새 키를 넣은 설치 파일을 사용자에게 다시 전달해야 합니다. 개인 키를 Git, 채팅, 빌드 로그에 남기지 않습니다.

저장소의 Settings → Secrets and variables → Actions에서 아래 세 항목을 등록합니다. 키는 파일 내용 전체를 입력합니다.

| 구분 | 이름 | 값 |
| --- | --- | --- |
| Variables | `TAURI_SIGNING_PUBLIC_KEY` | `GichanExcel.key.pub` 내용 |
| Secrets | `TAURI_SIGNING_PRIVATE_KEY` | `GichanExcel.key` 내용 |
| Secrets | `TAURI_SIGNING_PRIVATE_KEY_PASSWORD` | 생성할 때 지정한 암호 |

이 서명은 앱이 업데이트를 검증하는 데 사용합니다. Windows의 게시자 표시와 SmartScreen에 쓰이는 Authenticode 인증서는 별도입니다.

## 새 버전 게시

1. `package.json`과 `package-lock.json`, `src-tauri/tauri.conf.json`, `src-tauri/Cargo.toml`의 버전을 동일하게 올립니다. `cargo check --manifest-path src-tauri/Cargo.toml`로 `Cargo.lock`을 갱신합니다. 버전은 현재 공개 버전보다 높은 `숫자.숫자.숫자` 형식을 사용합니다.
2. 변경 사항을 검토하고 커밋한 뒤 [Release 워크플로](https://github.com/baggychani/GichanExcel/actions/workflows/release.yml)에서 해당 브랜치를 골라 실행합니다. 버전 입력란은 비워도 됩니다. 입력한다면 해당 커밋의 앱 버전과 일치해야 합니다. 변경 사항에는 사용자에게 알릴 내용을 짧은 한국어 문장으로 적습니다. 설치 안내는 앱에 전달되지 않습니다.
3. 수동 실행 대신 같은 버전의 태그를 원격에 올려도 됩니다. 예를 들어 앱 버전이 `2.0.0`이면 태그는 `v2.0.0`입니다. 태그로 실행하면 앱의 변경 사항은 비워 둡니다. 한 버전은 한 방식으로만 게시합니다.
4. [최신 릴리스](https://github.com/baggychani/GichanExcel/releases/latest)에 설치 파일, 같은 이름의 `.exe.sig`, [latest.json](https://github.com/baggychani/GichanExcel/releases/latest/download/latest.json)이 모두 게시됐는지 확인합니다. JSON의 `platforms.windows-x86_64.url`은 해당 태그의 설치 파일을 가리키고 `signature`는 해당 파일의 서명 문자열과 같아야 합니다.

워크플로는 테스트 후 공개 키를 포함한 앱을 빌드하고, 설치 파일을 묶을 때만 개인 키를 사용합니다. 배포 전에 서명 키 식별자와 서명에 기록된 버전을 대조합니다. [GitHub CLI](https://cli.github.com/manual/gh_release_create)는 세 파일을 초안에 첨부한 뒤 공개합니다. 업로드 실패로 초안이 남았다면 내용을 검토하고 정리한 뒤 재시도합니다. 이미 공개한 버전을 교체하려면 버전을 올려 새로 배포합니다.

## 로컬에서 서명된 설치 파일 만들기

기본 `npm run tauri -- build`는 공개 키 없이 로컬 확인용 설치 파일을 만듭니다. 앱 내 업데이트를 시험하려면 PowerShell 7에서 아래와 같이 빌드합니다. 공개 키를 담은 임시 설정 파일을 빌드와 패키징 양쪽에 적용합니다.

```powershell
$key = "$HOME\.tauri\GichanExcel.key"
$overlay = Join-Path $env:TEMP ("gichan-excel-" + [guid]::NewGuid() + ".json")
$target = "x86_64-pc-windows-msvc"
@{
  plugins = @{ updater = @{ pubkey = (Get-Content -LiteralPath "$key.pub" -Raw).Trim() } }
  bundle = @{ createUpdaterArtifacts = $true }
} | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $overlay -Encoding utf8NoBOM

try {
  npm run tauri -- build --target $target --no-bundle --config $overlay -- --locked
  if ($LASTEXITCODE) { throw '빌드에 실패했습니다.' }

  $env:TAURI_SIGNING_PRIVATE_KEY = $key
  $env:TAURI_SIGNING_PRIVATE_KEY_PASSWORD = Read-Host '서명 키 암호' -MaskInput
  npm run tauri -- bundle --target $target --bundles nsis --config $overlay
  if ($LASTEXITCODE) { throw '서명에 실패했습니다.' }
} finally {
  $env:TAURI_SIGNING_PRIVATE_KEY = $null
  $env:TAURI_SIGNING_PRIVATE_KEY_PASSWORD = $null
  Remove-Item -LiteralPath $overlay
}
```

`src-tauri/target/x86_64-pc-windows-msvc/release/bundle/nsis/`에서 `.exe`와 `.exe.sig`를 확인합니다. 이 과정에서는 릴리스를 게시하지 않습니다.

## 설치 후 확인

- 별도 Windows 테스트 환경에서 이전 서명 버전을 실행하고 새 버전으로 업데이트합니다. 앱에서 다운로드부터 설치 후 재실행까지 이어지는지 확인합니다.
- 수정한 문서가 남아 있을 때 저장을 취소하면 설치가 진행되지 않는지 확인합니다. 다른 창에서 편집 중인 문서가 강제로 닫히지 않는지도 확인합니다.
- 재실행한 버전, 문서 내용, 기존 파일 연결을 확인합니다. 인터넷이 끊긴 상태에서도 문서 열기와 저장이 되는지 확인합니다.
- 서명이나 버전이 일치하지 않는 테스트는 별도 테스트 키와 HTTPS 주소를 사용합니다. 공개 릴리스에 잘못된 파일을 올리지 않습니다.
