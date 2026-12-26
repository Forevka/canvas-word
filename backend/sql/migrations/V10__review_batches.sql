-- How far webhooks have told of what each user did with suggestions: the last review_ops
-- row covered. Suggestions are announced once their author has stopped, by whichever
-- server notices first, and this is what keeps two of them from saying the same.
-- Only added to, so a server of the version before runs on this database too.
CREATE TABLE IF NOT EXISTS review_batches (
    doc_id   uuid   NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
    user_id  text   NOT NULL,
    told     bigint NOT NULL,
    PRIMARY KEY (doc_id, user_id)
);
