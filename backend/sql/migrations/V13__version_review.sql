-- The last review_ops row there was when somebody named a version. Accepting an insertion
-- changes no text, so the version alone doesn't tell what was still a suggestion then.
-- NULL if a server from before this column named it: then the times of both have to do.
-- Only added to, so a server of the version before runs on this database too.
ALTER TABLE document_versions ADD COLUMN IF NOT EXISTS last_op bigint;
