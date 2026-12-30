// The sounds with which slides come. One at a time: the next one ends the one before.
export function createSounds(engine) {
  let playing = null;
  function stop() {
    if (!playing) return;
    playing.pause();
    URL.revokeObjectURL(playing.src);
    playing = null;
  }
  return {
    stop,
    /** @param {string} sound  see setTransitionSound() in engine/addon/slide-transitions.js */
    play(sound) {
      const [how, , file] = sound.split('/'), content = file && engine.transitionSound(file);
      stop();
      if (!content) return;
      playing = Object.assign(new Audio(URL.createObjectURL(content)), { loop: how === 'loop' });
      playing.play().catch(() => {}); // what the phone cannot play stays silent
    },
  };
}
