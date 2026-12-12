import hostConfig from "../host.config.json";

/** Task pane origin. `OPENUI_SOURCE_LOCATION` overrides host.config.json. */
export function sourceLocation(): string {
  const fromEnv =
    typeof process !== "undefined" ? process.env.OPENUI_SOURCE_LOCATION?.trim() : undefined;
  const raw = fromEnv || hostConfig.sourceLocation;
  return raw.replace(/\/$/, "");
}

export { hostConfig };
