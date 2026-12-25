-- Deleting a document moves it to the trash first: it can no longer be opened, but
-- comes back unchanged until it is deleted for good.
ALTER TABLE documents ADD COLUMN IF NOT EXISTS deleted_at timestamptz;
CREATE INDEX IF NOT EXISTS idx_documents_list ON documents (namespace, created_at DESC);

-- Image bytes may live in object storage instead; this row still says they exist.
ALTER TABLE media ALTER COLUMN bytes DROP NOT NULL;
ALTER TABLE media ADD COLUMN IF NOT EXISTS size bigint;
-- Stays nullable: a server of the version before may still be storing images without it.
UPDATE media SET size = octet_length(bytes) WHERE size IS NULL;

-- What was sent, so that it can be sent again.
ALTER TABLE webhook_deliveries ADD COLUMN IF NOT EXISTS body text;
CREATE INDEX IF NOT EXISTS idx_webhook_deliveries_created ON webhook_deliveries (created_at) WHERE body IS NOT NULL;
