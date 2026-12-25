// The dialog's first page, on the add-in's own address as Office requires.
// It builds the Identity sign-in address itself, so it can only send the user there.
import { loadConfig, authorizeUrl } from './auth.js';

const query = new URLSearchParams(location.search);
const callback = new URL('callback.html', location.href);

loadConfig()
  .then((config) =>
    location.replace(authorizeUrl(config, callback.href, query.get('challenge'), query.get('state'), query.get('culture'), query.has('login')))
  )
  .catch(() => {
    callback.search = 'error=not_configured';
    location.replace(callback.href);
  });
