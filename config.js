(function () {
  const { protocol, hostname, port } = window.location;
  const configuredBase = window.FILE_TRANSLATOR_API_BASE;
  const configuredPort = window.FILE_TRANSLATOR_API_PORT;

  let apiBase = configuredBase;
  if (!apiBase) {
    const defaultPort = '5001';
    let targetPort = configuredPort;

    if (typeof targetPort === 'undefined' || targetPort === null) {
      if (port && port !== '' && port !== '80' && port !== '443' && port !== '8000') {
        targetPort = port;
      } else {
        targetPort = defaultPort;
      }
    }

    const portSegment = targetPort ? `:${targetPort}` : '';
    apiBase = `${protocol}//${hostname}${portSegment}`;
  }

  window.FILE_TRANSLATOR_API_BASE = apiBase.replace(/\/$/, '');
})();
