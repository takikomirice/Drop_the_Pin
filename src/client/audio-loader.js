    let audioVendorBundlePromise = null;

    function requestAudioVendorBundle() {
      return new Promise(function(resolve, reject) {
        if (!window.__EDIT_TOKEN__ || typeof google === 'undefined' || !google.script || !google.script.run) {
          reject(new Error('Audio editor is unavailable.'));
          return;
        }
        google.script.run
          .withSuccessHandler(resolve)
          .withFailureHandler(reject)
          .getAudioVendorBundle({ __editToken: window.__EDIT_TOKEN__ });
      });
    }

    function installAndValidateAudioVendor(bundle) {
      if (!bundle || bundle.version !== '1.50.8' || typeof bundle.source !== 'string'
          || !bundle.source.trim() || /<\/script>/i.test(bundle.source)) {
        throw new Error('Audio editor components are invalid.');
      }

      const previousMedia = window.Mediabunny;
      const previousEncoder = window.MediabunnyMp3Encoder;
      const script = document.createElement('script');
      script.textContent = bundle.source;
      try {
        (document.head || document.documentElement).appendChild(script);
        const media = window.Mediabunny;
        const encoder = window.MediabunnyMp3Encoder;
        if (!media
            || typeof media.canEncodeAudio !== 'function'
            || typeof media.BufferTarget !== 'function'
            || typeof media.Output !== 'function'
            || typeof media.Mp3OutputFormat !== 'function'
            || typeof media.AudioBufferSource !== 'function'
            || !encoder
            || typeof encoder.registerMp3Encoder !== 'function') {
          throw new Error('Audio editor components could not be verified.');
        }
        return { version: bundle.version };
      } catch (error) {
        window.Mediabunny = previousMedia;
        window.MediabunnyMp3Encoder = previousEncoder;
        throw error;
      } finally {
        script.remove();
      }
    }

    function loadAudioVendorBundle() {
      if (audioVendorBundlePromise) return audioVendorBundlePromise;
      audioVendorBundlePromise = requestAudioVendorBundle()
        .then(installAndValidateAudioVendor)
        .catch(function(error) {
          audioVendorBundlePromise = null;
          throw error;
        });
      return audioVendorBundlePromise;
    }
