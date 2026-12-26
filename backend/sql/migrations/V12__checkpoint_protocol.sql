-- The protocol version of the server that wrote a snapshot. A server leaves out edits that
-- are newer than it is, so what it writes lacks them for good, and a newer one must not
-- start from that. A server from before this column says nothing. What is there already was
-- written before such edits could be stored, and counts as good.
-- Only added to, so a server of the version before runs on this database too.
ALTER TABLE snapshots ADD COLUMN IF NOT EXISTS protocol int DEFAULT 2;
ALTER TABLE snapshots ALTER COLUMN protocol DROP DEFAULT;
ALTER TABLE review_snapshots ADD COLUMN IF NOT EXISTS protocol int DEFAULT 2;
ALTER TABLE review_snapshots ALTER COLUMN protocol DROP DEFAULT;
