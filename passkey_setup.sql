-- V1: review first; run separately on the ISOLATED test database, as its app DB owner.
-- No writes to existing volunteer/attendance tables. Use the same direct DB role as Flask.
BEGIN;
CREATE TABLE IF NOT EXISTS public.gyt_passkey_users (
  volunteer_id text PRIMARY KEY,
  user_handle bytea NOT NULL UNIQUE CHECK (octet_length(user_handle)=32)
);
CREATE TABLE IF NOT EXISTS public.gyt_passkey_credentials (
  credential_id bytea PRIMARY KEY,
  credential_ref text NOT NULL UNIQUE,
  volunteer_id text NOT NULL REFERENCES public.gyt_passkey_users(volunteer_id),
  public_key bytea NOT NULL,
  sign_count bigint NOT NULL CHECK (sign_count BETWEEN 0 AND 4294967295),
  device_type text NOT NULL CHECK (device_type IN ('single_device','multi_device')),
  backed_up boolean NOT NULL,
  created_at timestamptz NOT NULL DEFAULT now(),
  last_used_at timestamptz,
  revoked_at timestamptz,
  CHECK (octet_length(credential_id) BETWEEN 1 AND 1024)
);
CREATE INDEX IF NOT EXISTS gyt_passkey_credentials_owner_idx
  ON public.gyt_passkey_credentials(volunteer_id) WHERE revoked_at IS NULL;
CREATE TABLE IF NOT EXISTS public.gyt_passkey_challenges (
  token_hash bytea PRIMARY KEY,
  browser_hash bytea NOT NULL,
  purpose text NOT NULL CHECK (purpose IN ('register','authenticate')),
  volunteer_id text REFERENCES public.gyt_passkey_users(volunteer_id),
  challenge bytea NOT NULL CHECK (octet_length(challenge)=32),
  expires_at timestamptz NOT NULL,
  CHECK ((purpose='register') = (volunteer_id IS NOT NULL))
);
CREATE INDEX IF NOT EXISTS gyt_passkey_challenges_exp_idx ON public.gyt_passkey_challenges(expires_at);
CREATE TABLE IF NOT EXISTS public.gyt_passkey_grants (
  token_hash bytea PRIMARY KEY,
  browser_hash bytea NOT NULL,
  credential_id bytea NOT NULL REFERENCES public.gyt_passkey_credentials(credential_id),
  purpose text NOT NULL CHECK (purpose='signin'),
  expires_at timestamptz NOT NULL
);
CREATE INDEX IF NOT EXISTS gyt_passkey_grants_exp_idx ON public.gyt_passkey_grants(expires_at);
CREATE TABLE IF NOT EXISTS public.gyt_passkey_limits (
  bucket_key bytea PRIMARY KEY,
  hits integer NOT NULL CHECK (hits >= 1),
  expires_at timestamptz NOT NULL
);
CREATE INDEX IF NOT EXISTS gyt_passkey_limits_exp_idx ON public.gyt_passkey_limits(expires_at);
-- Supabase API roles get no access, even if project default grants are permissive.
DO $$
DECLARE tab text; role_name text;
BEGIN
  FOREACH tab IN ARRAY ARRAY['gyt_passkey_users','gyt_passkey_credentials','gyt_passkey_challenges','gyt_passkey_grants','gyt_passkey_limits'] LOOP
    EXECUTE format('ALTER TABLE public.%I ENABLE ROW LEVEL SECURITY',tab);
    EXECUTE format('REVOKE ALL ON TABLE public.%I FROM PUBLIC',tab);
    FOREACH role_name IN ARRAY ARRAY['anon','authenticated','service_role'] LOOP
      IF EXISTS (SELECT 1 FROM pg_roles WHERE rolname=role_name) THEN
        EXECUTE format('REVOKE ALL ON TABLE public.%I FROM %I',tab,role_name);
      END IF;
    END LOOP;
  END LOOP;
END $$;
COMMIT;
