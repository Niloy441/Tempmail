import {useEffect, useRef} from 'react';
import * as THREE from 'three';
import {RoomEnvironment} from 'three/addons/environments/RoomEnvironment.js';

/**
 * Interactive 3D WebGL backdrop for the BartaDrop Auth Gate.
 * Uses a composite crystalline vault core, orbital rings, holographic nodes,
 * and a subtle drifting particle field with mouse/touch parallax.
 * Zero external assets; cleans up all GPU resources on unmount.
 */
export function AuthGateScene() {
  const containerRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const container = containerRef.current;
    if (!container) return;

    const prefersReducedMotion =
      typeof window !== 'undefined' &&
      window.matchMedia?.('(prefers-reduced-motion: reduce)').matches;

    const isSoftwareGl = (() => {
      try {
        const probe = document.createElement('canvas');
        const gl = probe.getContext('webgl2') || probe.getContext('webgl');
        if (!gl) return true;
        const ext = gl.getExtension('WEBGL_debug_renderer_info');
        const param = ext ? ext.UNMASKED_RENDERER_WEBGL : gl.RENDERER;
        const gpu = String(gl.getParameter(param));
        gl.getExtension('WEBGL_lose_context')?.loseContext();
        return /SwiftShader|llvmpipe|softpipe|Software|Basic Render/i.test(gpu);
      } catch {
        return true;
      }
    })();

    let renderer: THREE.WebGLRenderer;
    try {
      renderer = new THREE.WebGLRenderer({
        antialias: !isSoftwareGl,
        alpha: true,
        powerPreference: 'high-performance',
      });
    } catch {
      return;
    }

    renderer.outputColorSpace = THREE.SRGBColorSpace;
    renderer.toneMapping = THREE.ACESFilmicToneMapping;
    renderer.toneMappingExposure = 1.15;
    renderer.setPixelRatio(isSoftwareGl ? 1 : Math.min(window.devicePixelRatio || 1, 2));
    renderer.setSize(container.clientWidth || window.innerWidth, container.clientHeight || window.innerHeight);
    renderer.domElement.style.display = 'block';
    renderer.domElement.style.width = '100%';
    renderer.domElement.style.height = '100%';
    container.appendChild(renderer.domElement);

    const scene = new THREE.Scene();
    scene.fog = new THREE.FogExp2(0x040712, 0.048);

    const pmrem = new THREE.PMREMGenerator(renderer);
    const envTarget = pmrem.fromScene(new RoomEnvironment(), 0.04);
    scene.environment = envTarget.texture;
    pmrem.dispose();

    const width = container.clientWidth || window.innerWidth;
    const height = container.clientHeight || window.innerHeight;
    const camera = new THREE.PerspectiveCamera(50, width / Math.max(1, height), 0.1, 100);
    camera.position.set(0, 0.4, 9.2);

    // Studio lighting rig
    const ambient = new THREE.AmbientLight(0x8bb4ff, 0.55);
    scene.add(ambient);

    const keyLight = new THREE.DirectionalLight(0x60a5fa, 2.2);
    keyLight.position.set(5, 6, 7);
    scene.add(keyLight);

    const rimLight = new THREE.PointLight(0x38bdf8, 18, 22);
    rimLight.position.set(-5.5, 2.8, 3.2);
    scene.add(rimLight);

    const accentLight = new THREE.PointLight(0x6366f1, 16, 20);
    accentLight.position.set(5.5, -3.2, 2.5);
    scene.add(accentLight);

    // Track disposable resources
    const geometries: THREE.BufferGeometry[] = [];
    const materials: THREE.Material[] = [];
    const trackGeo = <T extends THREE.BufferGeometry>(g: T): T => {
      geometries.push(g);
      return g;
    };
    const trackMat = <T extends THREE.Material>(m: T): T => {
      materials.push(m);
      return m;
    };

    // Hero composite crystalline vault assembly (positioned gently left-of-center on desktop)
    const vaultGroup = new THREE.Group();
    scene.add(vaultGroup);

    const coreGeo = trackGeo(new THREE.OctahedronGeometry(1.18, 1));
    const coreMat = trackMat(
      new THREE.MeshPhysicalMaterial({
        color: 0x1d4ed8,
        emissive: 0x0ea5e9,
        emissiveIntensity: 0.42,
        metalness: 0.25,
        roughness: 0.14,
        clearcoat: 1.0,
        clearcoatRoughness: 0.08,
        transparent: true,
        opacity: 0.9,
      }),
    );
    const coreMesh = new THREE.Mesh(coreGeo, coreMat);
    vaultGroup.add(coreMesh);

    const wireGeo = trackGeo(new THREE.IcosahedronGeometry(1.62, 1));
    const wireMat = trackMat(
      new THREE.MeshBasicMaterial({
        color: 0x7dd3fc,
        wireframe: true,
        transparent: true,
        opacity: 0.26,
      }),
    );
    const wireShell = new THREE.Mesh(wireGeo, wireMat);
    vaultGroup.add(wireShell);

    // Three orbital metallic precision rings
    const ringMatA = trackMat(
      new THREE.MeshStandardMaterial({
        color: 0x38bdf8,
        emissive: 0x0284c7,
        emissiveIntensity: 0.35,
        metalness: 0.92,
        roughness: 0.18,
      }),
    );
    const ringMatB = trackMat(
      new THREE.MeshStandardMaterial({
        color: 0x818cf8,
        emissive: 0x4338ca,
        emissiveIntensity: 0.3,
        metalness: 0.88,
        roughness: 0.24,
      }),
    );
    const ringMatC = trackMat(
      new THREE.MeshStandardMaterial({
        color: 0x2dd4bf,
        emissive: 0x0f766e,
        emissiveIntensity: 0.32,
        metalness: 0.86,
        roughness: 0.22,
      }),
    );

    const ring1 = new THREE.Mesh(trackGeo(new THREE.TorusGeometry(2.35, 0.038, 16, 120)), ringMatA);
    ring1.rotation.set(Math.PI * 0.36, 0.25, 0);
    vaultGroup.add(ring1);

    const ring2 = new THREE.Mesh(trackGeo(new THREE.TorusGeometry(2.92, 0.028, 16, 140)), ringMatB);
    ring2.rotation.set(-Math.PI * 0.28, Math.PI * 0.2, 0.2);
    vaultGroup.add(ring2);

    const ring3 = new THREE.Mesh(trackGeo(new THREE.TorusGeometry(3.45, 0.022, 16, 160)), ringMatC);
    ring3.rotation.set(Math.PI * 0.48, -0.42, 0.15);
    vaultGroup.add(ring3);

    // Orbiting security node satellites (InstancedMesh for low draw calls)
    const nodeCount = 24;
    const nodeGeo = trackGeo(new THREE.OctahedronGeometry(0.11, 0));
    const nodeMat = trackMat(
      new THREE.MeshStandardMaterial({
        color: 0xe0f2fe,
        emissive: 0x38bdf8,
        emissiveIntensity: 0.9,
        metalness: 0.6,
        roughness: 0.2,
      }),
    );
    const nodes = new THREE.InstancedMesh(nodeGeo, nodeMat, nodeCount);
    const dummy = new THREE.Object3D();
    const nodeMeta = Array.from({length: nodeCount}, (_, i) => ({
      radius: i % 3 === 0 ? 2.35 : i % 3 === 1 ? 2.92 : 3.45,
      angle: (i / nodeCount) * Math.PI * 2,
      speed: 0.28 + (i % 5) * 0.06,
      tilt: i % 3 === 0 ? 0.65 : i % 3 === 1 ? -0.58 : 0.92,
      scale: 0.72 + (i % 4) * 0.2,
    }));
    vaultGroup.add(nodes);

    // Floating crystalline prism shards in outer space
    const shardCount = 14;
    const shardGeo = trackGeo(new THREE.TetrahedronGeometry(0.26, 0));
    const shardMat = trackMat(
      new THREE.MeshPhysicalMaterial({
        color: 0x60a5fa,
        emissive: 0x1e3a8a,
        emissiveIntensity: 0.4,
        metalness: 0.35,
        roughness: 0.18,
        clearcoat: 1.0,
        transparent: true,
        opacity: 0.72,
      }),
    );
    const shards: Array<{mesh: THREE.Mesh; baseY: number; speed: number; phase: number}> = [];
    for (let i = 0; i < shardCount; i += 1) {
      const mesh = new THREE.Mesh(shardGeo, shardMat);
      const ang = (i / shardCount) * Math.PI * 2;
      const dist = 4.6 + (i % 3) * 1.45;
      const baseY = ((i % 5) - 2) * 1.05;
      mesh.position.set(Math.cos(ang) * dist, baseY, -1.6 - (i % 4) * 1.15);
      mesh.scale.setScalar(0.75 + (i % 3) * 0.35);
      scene.add(mesh);
      shards.push({mesh, baseY, speed: 0.35 + (i % 4) * 0.12, phase: i * 0.8});
    }

    // Starfield nebula particles
    const starCount = 460;
    const positions = new Float32Array(starCount * 3);
    const colors = new Float32Array(starCount * 3);
    const palette = [
      new THREE.Color(0x60a5fa),
      new THREE.Color(0x38bdf8),
      new THREE.Color(0x818cf8),
      new THREE.Color(0x2dd4bf),
      new THREE.Color(0xe0f2fe),
    ];
    for (let i = 0; i < starCount; i += 1) {
      const r = 6 + Math.random() * 14;
      const theta = Math.random() * Math.PI * 2;
      const phi = Math.acos(2 * Math.random() - 1);
      positions[i * 3] = r * Math.sin(phi) * Math.cos(theta);
      positions[i * 3 + 1] = r * Math.sin(phi) * Math.sin(theta) * 0.68;
      positions[i * 3 + 2] = r * Math.cos(phi) - 3;
      const c = palette[i % palette.length];
      colors[i * 3] = c.r;
      colors[i * 3 + 1] = c.g;
      colors[i * 3 + 2] = c.b;
    }
    const starGeo = trackGeo(new THREE.BufferGeometry());
    starGeo.setAttribute('position', new THREE.BufferAttribute(positions, 3));
    starGeo.setAttribute('color', new THREE.BufferAttribute(colors, 3));
    const starMat = trackMat(
      new THREE.PointsMaterial({
        size: 0.085,
        vertexColors: true,
        transparent: true,
        opacity: 0.82,
        depthWrite: false,
      }),
    );
    const stars = new THREE.Points(starGeo, starMat);
    scene.add(stars);

    // Subtle glowing horizon grid plane far below
    const gridHelper = new THREE.GridHelper(32, 28, 0x1e3a8a, 0x0f172a);
    gridHelper.position.y = -4.2;
    scene.add(gridHelper);

    // Pointer parallax
    const pointer = {x: 0, y: 0, tx: 0, ty: 0};
    const onPointerMove = (e: PointerEvent) => {
      pointer.tx = (e.clientX / Math.max(1, window.innerWidth) - 0.5) * 2;
      pointer.ty = (e.clientY / Math.max(1, window.innerHeight) - 0.5) * 2;
    };
    window.addEventListener('pointermove', onPointerMove, {passive: true});

    const onResize = () => {
      if (!container) return;
      const w = container.clientWidth || window.innerWidth;
      const h = container.clientHeight || window.innerHeight;
      camera.aspect = w / Math.max(1, h);
      camera.updateProjectionMatrix();
      renderer.setSize(w, h);
    };
    window.addEventListener('resize', onResize);

    let disposed = false;
    let frameId = 0;
    const clock = new THREE.Clock();

    const updateScene = (elapsed: number) => {
      pointer.x += (pointer.tx - pointer.x) * 0.05;
      pointer.y += (pointer.ty - pointer.y) * 0.05;

      const isWide = window.innerWidth >= 1024;
      vaultGroup.position.x = isWide ? -2.3 : 0;
      vaultGroup.position.y = isWide ? Math.sin(elapsed * 0.65) * 0.16 : 1.15 + Math.sin(elapsed * 0.65) * 0.12;
      vaultGroup.scale.setScalar(isWide ? 1.0 : 0.72);

      coreMesh.rotation.y = elapsed * 0.38;
      coreMesh.rotation.x = elapsed * 0.22;
      wireShell.rotation.y = -elapsed * 0.22;
      wireShell.rotation.z = elapsed * 0.16;

      ring1.rotation.z = elapsed * 0.28;
      ring2.rotation.z = -elapsed * 0.22;
      ring3.rotation.x = Math.PI * 0.48 + Math.sin(elapsed * 0.3) * 0.14;
      ring3.rotation.z = elapsed * 0.16;

      for (let i = 0; i < nodeCount; i += 1) {
        const m = nodeMeta[i];
        const a = m.angle + elapsed * m.speed;
        const x = Math.cos(a) * m.radius;
        const y = Math.sin(a) * m.radius * Math.sin(m.tilt);
        const z = Math.sin(a) * m.radius * Math.cos(m.tilt);
        dummy.position.set(x, y, z);
        dummy.rotation.set(elapsed * 0.8 + i, elapsed * 0.6 + i, 0);
        dummy.scale.setScalar(m.scale);
        dummy.updateMatrix();
        nodes.setMatrixAt(i, dummy.matrix);
      }
      nodes.instanceMatrix.needsUpdate = true;

      for (const s of shards) {
        s.mesh.position.y = s.baseY + Math.sin(elapsed * s.speed + s.phase) * 0.28;
        s.mesh.rotation.x = elapsed * 0.25 + s.phase;
        s.mesh.rotation.y = elapsed * 0.34 + s.phase;
      }

      stars.rotation.y = elapsed * 0.025;
      gridHelper.position.z = (elapsed * 0.6) % (32 / 28);

      camera.position.x = pointer.x * 0.65;
      camera.position.y = 0.4 - pointer.y * 0.45;
      camera.lookAt(isWide ? -0.35 : 0, 0, 0);
    };

    const afterDraw = (cb: () => void) => {
      const gl = renderer.getContext() as WebGL2RenderingContext;
      if (typeof gl.fenceSync !== 'function') {
        frameId = window.setTimeout(cb, 80);
        return;
      }
      const sync = gl.fenceSync(gl.SYNC_GPU_COMMANDS_COMPLETE, 0);
      gl.flush();
      const poll = () => {
        if (disposed) {
          if (sync) gl.deleteSync(sync);
          return;
        }
        const state = sync && gl.getSyncParameter(sync, gl.SYNC_STATUS);
        if (state === gl.UNSIGNALED) {
          frameId = window.setTimeout(poll, 6);
        } else {
          if (sync) gl.deleteSync(sync);
          frameId = window.setTimeout(cb, 80);
        }
      };
      frameId = window.setTimeout(poll, 6);
    };

    const tick = () => {
      if (disposed) return;
      updateScene(clock.getElapsedTime());
      renderer.render(scene, camera);
      if (prefersReducedMotion) return;
      if (isSoftwareGl) {
        afterDraw(tick);
      } else {
        frameId = window.requestAnimationFrame(tick);
      }
    };

    tick();

    return () => {
      disposed = true;
      window.cancelAnimationFrame(frameId);
      window.clearTimeout(frameId);
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('resize', onResize);
      envTarget.dispose();
      geometries.forEach((g) => g.dispose());
      materials.forEach((m) => m.dispose());
      renderer.dispose();
      if (renderer.domElement.parentNode === container) {
        container.removeChild(renderer.domElement);
      }
    };
  }, []);

  return (
    <div
      ref={containerRef}
      aria-hidden="true"
      className="fixed inset-0 z-0 overflow-hidden bg-[radial-gradient(circle_at_28%_22%,#0f1f4a_0%,#070c1e_46%,#03050c_100%)]"
    />
  );
}
