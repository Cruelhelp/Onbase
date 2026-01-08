(() => {
  const fileInput = document.getElementById('excelFile');
  const fileName = document.getElementById('fileName');
  const message = document.getElementById('message');
  const statusBar = document.getElementById('status');
  const statusLog = document.getElementById('statusStream');
  const form = document.getElementById('filter-form');

  if (fileInput && fileName) {
    fileInput.addEventListener('change', () => {
      const file = fileInput.files && fileInput.files[0];
      fileName.textContent = file ? file.name : 'No file selected';
    });
  }

  function setStatus(text) {
    if (statusBar) {
      statusBar.textContent = text;
    }
  }

  function appendStatus(text, type = 'info') {
    if (!statusLog) {
      return;
    }
    const entry = document.createElement('div');
    entry.className = `status-entry status-${type}`;
    const time = document.createElement('span');
    time.className = 'status-time';
    const now = new Date();
    time.textContent = now.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    const body = document.createElement('span');
    body.textContent = text;
    entry.appendChild(time);
    entry.appendChild(body);
    statusLog.appendChild(entry);
    statusLog.scrollTop = statusLog.scrollHeight;
  }

  function showError(text) {
    if (message) {
      message.textContent = text;
      message.classList.add('is-visible');
    }
    appendStatus(text, 'error');
    setStatus('Error');
  }

  if (message) {
    const params = new URLSearchParams(window.location.search);
    const error = params.get('error');
    if (error) {
      showError(error);
    }
  }

  async function handleSubmit(event) {
    event.preventDefault();
    if (!form) {
      return;
    }

    if (message) {
      message.textContent = '';
      message.classList.remove('is-visible');
    }

    setStatus('Processing...');
    appendStatus('Validating inputs...');

    const formData = new FormData(form);
    const file = fileInput && fileInput.files ? fileInput.files[0] : null;
    if (!file) {
      showError('Please upload a valid Excel file.');
      return;
    }

    appendStatus('Uploading file...');

    try {
      const response = await fetch('/', {
        method: 'POST',
        body: formData,
        headers: {
          'x-onbase-client': 'fetch'
        }
      });

      if (!response.ok) {
        let errorText = 'An unexpected error occurred while processing the file.';
        const contentType = response.headers.get('content-type') || '';
        if (contentType.includes('application/json')) {
          const payload = await response.json();
          if (payload && payload.error) {
            errorText = payload.error;
          }
        }
        showError(errorText);
        return;
      }

      appendStatus('Filtering rows...');
      const blob = await response.blob();

      const disposition = response.headers.get('content-disposition') || '';
      let fileNameValue = 'FilteredDocuments.xlsx';
      const match = disposition.match(/filename="(.+?)"/i);
      if (match && match[1]) {
        fileNameValue = match[1];
      }

      appendStatus('Preparing download...');
      const url = window.URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = fileNameValue;
      document.body.appendChild(link);
      link.click();
      link.remove();
      window.URL.revokeObjectURL(url);

      appendStatus('Download ready.', 'success');
      setStatus('Ready');
    } catch (error) {
      console.error(error);
      showError('An unexpected error occurred while processing the file.');
    }
  }

  if (form) {
    form.addEventListener('submit', handleSubmit);
  }

  setStatus('Ready');
  appendStatus('Ready.');
})();
