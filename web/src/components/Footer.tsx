const REPO_FILE_URL = 'https://github.com/peterkhayes/ot-soft-web/blob/main/'

/** A link to a file in the GitHub repository, opened in a new tab. */
function RepoDocLink({ file, children }: { file: string; children: React.ReactNode }) {
  return (
    <a href={REPO_FILE_URL + file} target="_blank" rel="noopener noreferrer">
      {children}
    </a>
  )
}

export default function Footer() {
  return (
    <footer className="site-footer">
      <div className="footer-divider"></div>
      <p>
        OTSoft &middot; Version 2.7 &middot; <RepoDocLink file="README.md">About</RepoDocLink>{' '}
        &middot; <RepoDocLink file="ENCODING.md">Text encoding</RepoDocLink>
      </p>
    </footer>
  )
}
