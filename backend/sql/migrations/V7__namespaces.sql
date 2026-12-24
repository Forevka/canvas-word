-- Namespaces: an opaque partition (one app, customer or environment) that every
-- access token carries. A row is only visible inside its own namespace; existing
-- data lands in 'default', which is also what an unauthenticated ("open") server
-- uses.

ALTER TABLE documents  ADD COLUMN namespace text NOT NULL DEFAULT 'default';
ALTER TABLE webhooks   ADD COLUMN namespace text NOT NULL DEFAULT 'default';
ALTER TABLE api_tokens ADD COLUMN namespace text NOT NULL DEFAULT 'default';

-- User ids and content hashes are only unique per namespace: two apps may both
-- have a user "1", and one app must not learn that another stores the same image.
ALTER TABLE users ADD COLUMN namespace text NOT NULL DEFAULT 'default';
ALTER TABLE users DROP CONSTRAINT users_pkey, ADD PRIMARY KEY (namespace, id);
ALTER TABLE media ADD COLUMN namespace text NOT NULL DEFAULT 'default';
ALTER TABLE media DROP CONSTRAINT media_pkey, ADD PRIMARY KEY (namespace, hash);

CREATE INDEX idx_documents_namespace ON documents (namespace, created_at DESC);

-- Which documents an image was stored for. Reading an image goes through a
-- document the caller may open, so knowing a hash is not enough.
CREATE TABLE document_media (
    doc_id  uuid NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
    hash    text NOT NULL,
    PRIMARY KEY (doc_id, hash)
);
CREATE INDEX idx_document_media_hash ON document_media (hash);

INSERT INTO document_media (doc_id, hash)
SELECT s.doc_id, m #>> '{}' FROM snapshots s, jsonb_path_query(s.doc, 'strict $.**.mediaId') m
 WHERE jsonb_typeof(m) = 'string'
UNION
SELECT c.doc_id, m #>> '{}' FROM changes c, jsonb_path_query(c.ops, 'strict $.**.mediaId') m
 WHERE jsonb_typeof(m) = 'string';
