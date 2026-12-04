(function () {
  function chain(onSuccess, onFailure) {
    return new Proxy({}, {
      get(_target, name) {
        if (name === 'withSuccessHandler') return (callback) => chain(callback, onFailure);
        if (name === 'withFailureHandler') return (callback) => chain(onSuccess, callback);
        return (...args) => parent.tbopsCall(name, args).then(
          (result) => onSuccess?.(result),
          (error) => onFailure?.({ message: error.message }),
        );
      },
    });
  }
  window.google = { script: { run: chain() } };
})();
