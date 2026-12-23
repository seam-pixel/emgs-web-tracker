alter table watchlists add column if not exists updated_at timestamptz default now();
alter table watchlists add column if not exists last_synced_at timestamptz;
