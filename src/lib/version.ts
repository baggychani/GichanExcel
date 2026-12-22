import packageJson from "../../package.json";
import tauriConfig from "../../src-tauri/tauri.conf.json";

export const APP_NAME = tauriConfig.productName;
/** 앱 버전 — package.json과 동기화됩니다. */
export const APP_VERSION = packageJson.version;
