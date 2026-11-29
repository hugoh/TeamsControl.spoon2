/** The settings of TeamsControl that its modules read. */
export interface Settings {
  teamsBundleID: string;
  activationTimeout: number;
  clickSettleDelay: number;
  clickSettleMaxRetries: number;
  menubarStatusDot: boolean;
  menubarPollInterval: number;
  apiPort: number;
  apiRetryInterval: number;
  apiConfirmTimeout: number;
  apiMaxRetries: number;
  verbose: boolean;
  version?: string;
}

export interface Log {
  debug(text: string): void;
  info(text: string): void;
  warn(text: string): void;
  error(text: string): void;
}

/** Whether the microphone is muted, or why that is not known. */
export type Muted = { muted: boolean } | { reason: string };
