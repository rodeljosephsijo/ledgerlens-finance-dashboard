export function asyncHandler(fn) {
  return (req, res, next) => {
    Promise.resolve(fn(req, res, next)).catch(next);
  };
}

export function errorHandler(err, _req, res, _next) {
  if (err?.name === 'ZodError') {
    return res.status(400).json({
      error: 'Validation failed.',
      details: err.errors.map((e) => ({ path: e.path.join('.'), message: e.message })),
    });
  }
  if (err?.code === 'LIMIT_FILE_SIZE') {
    return res.status(413).json({ error: 'File exceeds the 20 MB upload limit.' });
  }
  if (err?.code === 'LIMIT_FILE_COUNT') {
    return res.status(400).json({ error: 'Too many files uploaded in a single batch (max 10).' });
  }
  if (err?.name === 'CastError') {
    return res.status(400).json({ error: 'Invalid identifier format.' });
  }
  if (err?.code === 11000) {
    return res.status(409).json({ error: 'A record with that unique value already exists.' });
  }
  const status = err?.statusCode || err?.status || 500;
  const message = status < 500 ? err.message : 'Internal server error.';
  if (status >= 500) {
    console.error('[server-error]', err?.message || err);
  }
  return res.status(status).json({ error: message });
}

export function httpError(statusCode, message) {
  const err = new Error(message);
  err.statusCode = statusCode;
  return err;
}
