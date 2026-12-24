// Which database this copy of the app talks to. The test site and the live site differ only in this file.
// The URL and the "publishable" key are meant to be public (sign-in and database rules protect the data).
// NEVER put a secret key, service_role key or password here.
window.BSM_CONFIG = {
  env: 'test',            // 'test' shows the orange TEST bar; 'live' hides it
  supabaseUrl: 'https://ossjzhvjtvgoyxumkglr.supabase.co', // https://xxxx.supabase.co
  publishableKey: 'sb_publishable_DZytfo8H0LXbo2YksWk2Yw_0sGjqllC', // sb_publishable_...
};
