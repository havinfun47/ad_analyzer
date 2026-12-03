-- Private client share links and the agency's written notes.
--
-- client_links: one random key per shareable link. The key alone decides which ad
-- account a visitor can see: the client-report function looks it up and only ever
-- queries that account. Revoke a link by setting revoked_at (or delete the row).
--
-- client_notes: Summary / Next Steps text and Analysis targets, so clients opening
-- a link see what the agency wrote. Only the client-report function writes them,
-- after checking the writer is the agency.
--
-- Both tables are service-role only: RLS on, no policies, no grants to API roles.

create table public.client_links (
  key            text primary key
                 default translate(encode(extensions.gen_random_bytes(24), 'base64'), '+/', '-_'),
  client_key     text not null check (client_key ~ '^[a-z0-9]+$'),
  ad_account_id  text not null check (ad_account_id ~ '^act_[0-9]+$'),
  label          text,
  created_at     timestamptz not null default now(),
  expires_at     timestamptz,
  revoked_at     timestamptz
);
create index client_links_client_key_idx on public.client_links (client_key);

alter table public.client_links enable row level security;
revoke all on public.client_links from anon, authenticated;

create table public.client_notes (
  client_key  text not null check (client_key ~ '^[a-z0-9]+$'),
  note_key    text not null check (note_key ~ '^[a-z0-9_:.-]{1,100}$'),
  content     text not null,
  updated_at  timestamptz not null default now(),
  primary key (client_key, note_key)
);

alter table public.client_notes enable row level security;
revoke all on public.client_notes from anon, authenticated;
