export default function Footer() {
  return (
    <footer className="site-footer">
      <div className="footer-divider"></div>
      <p>
        OTSoft &middot; Version 2.7 &middot;{' '}
        <a
          href="https://github.com/peterkhayes/ot-soft-web/blob/main/README.md"
          target="_blank"
          rel="noopener noreferrer"
        >
          About
        </a>
      </p>
      <p>
        Downloads are saved in the encoding of the loaded file (Windows-1252 or UTF-8). UTF-8 files
        with non-ASCII text start with a byte-order mark so Excel reads them correctly; in R, use{' '}
        <code>read.delim(file, fileEncoding = &quot;UTF-8-BOM&quot;)</code>.
      </p>
    </footer>
  )
}
