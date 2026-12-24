-- Opening a document must not replay its whole history. The snapshots table already
-- allows later versions; the review log gets the same: the folded overlay at a
-- version, plus the last review_ops row it contains.
CREATE TABLE review_snapshots (
    doc_id      uuid   NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
    version     bigint NOT NULL,
    last_op     bigint NOT NULL,
    layer       jsonb  NOT NULL,
    created_at  timestamptz NOT NULL DEFAULT now(),
    PRIMARY KEY (doc_id, version)
);

-- The client's id for a review op, so one resent after a dropped connection is
-- stored once.
ALTER TABLE review_ops ADD COLUMN op_id text;
CREATE UNIQUE INDEX idx_review_ops_op_id ON review_ops (doc_id, op_id);

-- When the server last accepted anything for a document, for retention. (changes.ts is
-- the author's clock.) Existing documents count from now.
ALTER TABLE documents ADD COLUMN updated_at timestamptz NOT NULL DEFAULT now();

-- Versions people chose to name. The content comes from the history; this only
-- points into it.
CREATE TABLE document_versions (
    id          uuid PRIMARY KEY DEFAULT gen_random_uuid(),
    doc_id      uuid   NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
    version     bigint NOT NULL,
    name        text   NOT NULL,
    created_by  text,
    created_at  timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX idx_document_versions_doc ON document_versions (doc_id, version DESC);
