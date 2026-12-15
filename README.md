# c14h19no2.nl

A single static page: `index.html` (with inline CSS and JS), `favicon.svg` and `.well-known/security.txt`. No framework or build tooling is needed to serve it.

## GitHub stats

The project cards show stars, recent commits and a commit sparkline. Those numbers are baked into `index.html` at build time, so visitors' browsers never contact GitHub.

```sh
node scripts/build-github.mjs
```

The script fetches the four featured repositories from the GitHub API and rewrites the data between the `/*gh*/ ... /*/gh*/` markers in `index.html`. To feature other repositories, edit `REPOS` in the script and the `projects` list in `index.html`.

`.github/workflows/deploy.yml` runs the script and deploys to GitHub Pages on every push to `main` and once a day. To use it, set **Settings → Pages → Source** to **GitHub Actions** and add a `CNAME` file containing `c14h19no2.nl`.

## security.txt

`.well-known/security.txt` tells researchers how to report a vulnerability (RFC 9116). **Renew `Expires` before 1 December 2027.**

### Adding a PGP key

Generate the key on your own machine. The private key never leaves it.

```sh
gpg --quick-generate-key "Sven van de Lagemaat <contact@c14h19no2.nl>" ed25519 sign,cert 2y
gpg --list-keys contact@c14h19no2.nl          # copy the 40-character fingerprint
gpg --quick-add-key <FINGERPRINT> cv25519 encr 2y
gpg --armor --export contact@c14h19no2.nl > pgp-key.txt
```

Then:

1. In `.well-known/security.txt`, uncomment the `Encryption:` line.
2. Optionally sign the file so reporters can verify it is yours:
   `gpg --clearsign --local-user contact@c14h19no2.nl --output security.txt.asc .well-known/security.txt`,
   then replace `.well-known/security.txt` with the signed output.
3. Back up the private key offline: `gpg --armor --export-secret-keys contact@c14h19no2.nl > private-key-BACKUP.asc`. Never commit it.
