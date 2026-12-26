-- When a webhook delivery that failed is tried again; null if it isn't. While a server is
-- trying, this is when another one takes over in case the first was stopped.
-- Only added to, so a server of the version before runs on this database too.
ALTER TABLE webhook_deliveries ADD COLUMN IF NOT EXISTS retry_at timestamptz;
CREATE INDEX IF NOT EXISTS idx_webhook_deliveries_retry ON webhook_deliveries (retry_at) WHERE retry_at IS NOT NULL;
