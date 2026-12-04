// Apply the host's choice before the editor mounts. Later switches update the same root.
const appearance=new URLSearchParams(location.search).get('appearance');
document.documentElement.dataset.officeTheme=appearance==='dark'||appearance==='light'
  ?appearance:matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light';
