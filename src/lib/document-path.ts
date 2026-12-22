// Windows 경로 비교에만 사용한다. 표시·저장·복구에는 원래 경로를 그대로 쓴다.
export function documentPathKey(path: string): string {
  return path.replace(/\\/g, "/").toLowerCase();
}
