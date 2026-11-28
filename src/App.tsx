import { useCallback, useEffect, useRef, useState } from 'react'
import { Editor, Tldraw, createShapeId } from 'tldraw'
import type { AccountInfo } from '@azure/msal-browser'
import 'tldraw/tldraw.css'
import { UniversalCardUtil } from './UniversalCard'
import type { UniversalCardShapeProps } from './UniversalCard'
import { getAccount, getToken, getTokenSilent, isConfigured, signIn, signOut } from './auth'
import { fetchUpcomingEvents } from './graph'
import { fitCardSize } from './fit'
import { ensureMuseGif, restoreMuseGif } from './museGif'
import {
  addPhotoToBoard,
  blobToDataUrl,
  boardPhotoHashes,
  boardPhotoPaths,
  compressPhoto,
  downloadPhoto,
  ensurePhotosFolder,
  hashBlob,
  listAppPhotos,
  uploadPhoto,
  type OneDrivePhoto,
} from './photos'
import { PhotoPicker } from './PhotoPicker'
import { syncCalendarEvents } from './sync'
import { Screensaver, type ScreensaverItem } from './Screensaver'
import {
  addVideoToBoard,
  boardVideoHashes,
  downloadVideo,
  ensureVideosFolder,
  extractPoster,
  uploadVideo,
} from './videos'
import { attachCloudSave, initCloudBoard, uploadBoardFile, downloadBoardFile, fetchNewerCloudBoard, isCloudDirty, setCloudMarker } from './onedrive'
import type { CloudBoardFile } from './onedrive'
import { SCOPES, TLDRAW_LICENSE_KEY } from './config'

const shapeUtils = [UniversalCardUtil]

/** Ítems del tablero para el salvapantallas (excluye el GIF de Muse). */
function readBoardItemsSync(editor: Editor): Array<
  | { kind: 'photo'; src: string; name: string }
  | { kind: 'video'; path: string; name: string; posterSrc: string }
> {
  const items: Array<
    | { kind: 'photo'; src: string; name: string }
    | { kind: 'video'; path: string; name: string; posterSrc: string }
  > = []
  for (const a of editor.getAssets()) {
    if (a.type !== 'image') continue
    const meta = a.meta as Record<string, unknown> | undefined
    if (typeof meta?.onedrivePath !== 'string') continue
    const src = (a.props as { src?: string }).src ?? ''
    const name = (a.props as { name?: string }).name ?? 'foto'
    if (!src) continue
    if (meta.isVideo === true) {
      items.push({ kind: 'video', path: meta.onedrivePath, name, posterSrc: src })
    } else {
      items.push({ kind: 'photo', src, name })
    }
  }
  return items
}

/**
 * Ítems listos para el salvapantallas: las fotos van tal cual y cada
 * video se descarga de OneDrive (en paralelo) para reproducirlo entero.
 * Si un video no se puede descargar (o no hay sesión), entra con su
 * póster como foto para no romper la rotación.
 */
async function readBoardItems(
  editor: Editor,
  token: string | null,
): Promise<ScreensaverItem[]> {
  const scanned = readBoardItemsSync(editor)
  return Promise.all(
    scanned.map(async (it) => {
      if (it.kind === 'photo') return it
      if (!token) {
        return {
          kind: 'video' as const,
          src: it.posterSrc,
          name: it.name,
          videoSrc: '',
        }
      }
      try {
        const blob = await downloadVideo(token, it.path)
        return {
          kind: 'video' as const,
          src: it.posterSrc,
          name: it.name,
          videoSrc: URL.createObjectURL(blob),
        }
      } catch {
        return {
          kind: 'video' as const,
          src: it.posterSrc,
          name: it.name,
          videoSrc: '',
        }
      }
    }),
  )
}

/** Libera las URLs blob: de los videos de una lista del salvapantallas. */
function revokeVideoUrls(items: ScreensaverItem[]): void {
  for (const it of items) {
    if (it.kind === 'video' && it.videoSrc.startsWith('blob:')) {
      URL.revokeObjectURL(it.videoSrc)
    }
  }
}

function createCard(editor: Editor, kind: string, title: string) {
  const bounds = editor.getViewportPageBounds()
  const jitter = Math.random() * 60 - 30
  const base: UniversalCardShapeProps = {
    w: 212,
    h: 120,
    kind,
    title,
    body: '',
    done: false,
  }
  // La tarjeta de progreso es un panel con gráficas: tamaño fijo grande,
  // sin el auto-ajuste de texto de las demás tarjetas.
  const { w, h } =
    kind === 'progreso' ? { w: 360, h: 560 } : fitCardSize(base)
  editor.createShape({
    id: createShapeId(),
    type: 'universal-card',
    x: bounds.center.x - w / 2 + jitter,
    y: bounds.center.y - h / 2 + jitter,
    props: { ...base, w, h },
  })
}

export default function App() {
  const editorRef = useRef<Editor | null>(null)
  const autoSyncedRef = useRef(false)
  const cloudInitRef = useRef<Promise<boolean> | null>(null)
  const pollRef = useRef<number | null>(null)
  const photoInputRef = useRef<HTMLInputElement | null>(null)
  const videoInputRef = useRef<HTMLInputElement | null>(null)
  const [account, setAccount] = useState<AccountInfo | null>(null)
  const [authBusy, setAuthBusy] = useState(false)
  const [syncBusy, setSyncBusy] = useState(false)
  const [syncMsg, setSyncMsg] = useState<string | null>(null)
  const [cloudReady, setCloudReady] = useState(false)
  const [cloudInitDone, setCloudInitDone] = useState(false)
  const [cloudUpdate, setCloudUpdate] = useState<CloudBoardFile | null>(null)
  const [cloudMsg, setCloudMsg] = useState<string | null>(null)
  const [cloudBusy, setCloudBusy] = useState(false)
  const [photoBusy, setPhotoBusy] = useState(false)
  const [videoBusy, setVideoBusy] = useState(false)
  const [pickerOpen, setPickerOpen] = useState(false)
  const [pickerPhotos, setPickerPhotos] = useState<OneDrivePhoto[] | null>(null)
  const [pickerOnBoard, setPickerOnBoard] = useState<Set<string>>(new Set())
  const [pickerBusy, setPickerBusy] = useState<string | null>(null)
  const [pickerNote, setPickerNote] = useState<string | null>(null)
  const [debugError, setDebugError] = useState<string | null>(null)
  const [screensaverOn, setScreensaverOn] = useState(false)
  const [screensaverItems, setScreensaverItemsState] = useState<ScreensaverItem[]>([])
  const screensaverItemsRef = useRef<ScreensaverItem[]>([])
  // Cambia la lista del salvapantallas liberando las URLs blob: de los
  // videos de la lista anterior (si no, cada actualización las acumula).
  const setScreensaverItems = useCallback((items: ScreensaverItem[]) => {
    revokeVideoUrls(screensaverItemsRef.current)
    screensaverItemsRef.current = items
    setScreensaverItemsState(items)
  }, [])
  const screensaverOnRef = useRef(false)
  // Minutos sin actividad para entrar al salvapantallas (0 = apagado).
  const [idleMinutes, setIdleMinutes] = useState<number>(() => {
    try {
      const v = window.localStorage.getItem('tablero-screensaver-min')
      return v === null ? 5 : Number(v) || 0
    } catch {
      return 5
    }
  })

  useEffect(() => {
    screensaverOnRef.current = screensaverOn
  })

  /**
   * Salvapantallas: tras idleMinutes sin actividad (mover, tocar, teclear
   * o rodar), las fotos y videos del tablero pasan a pantalla completa
   * uno a uno (cada video se reproduce entero). Cualquier actividad lo
   * cierra y reinicia el conteo. Sin fotos ni videos no entra.
   */
  useEffect(() => {
    if (idleMinutes <= 0) return
    let timer: number | undefined
    const arm = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(() => {
        if (document.hidden) {
          arm()
          return
        }
        const editor = editorRef.current
        if (!editor) return
        void (async () => {
          // Los videos se descargan de OneDrive antes de entrar, para
          // que la rotación no se detenga a mitad de uno.
          const items = await readBoardItems(
            editor,
            await getTokenSilent(SCOPES.files),
          )
          if (items.length === 0) {
            arm()
            return
          }
          setScreensaverItems(items)
          setScreensaverOn(true)
        })()
      }, idleMinutes * 60000)
    }
    const onActivity = () => {
      if (screensaverOnRef.current) setScreensaverOn(false)
      arm()
    }
    const events = ['pointerdown', 'pointermove', 'keydown', 'wheel', 'touchstart']
    events.forEach((ev) => window.addEventListener(ev, onActivity, { passive: true }))
    arm()
    return () => {
      window.clearTimeout(timer)
      events.forEach((ev) => window.removeEventListener(ev, onActivity))
    }
  }, [idleMinutes])

  useEffect(() => {
    return () => {
      if (pollRef.current !== null) window.clearInterval(pollRef.current)
    }
  }, [])

  useEffect(() => {
    const onError = (e: ErrorEvent) => setDebugError(e.message || 'Error desconocido')
    const onRejection = (e: PromiseRejectionEvent) =>
      setDebugError(e.reason instanceof Error ? e.reason.message : String(e.reason))
    window.addEventListener('error', onError)
    window.addEventListener('unhandledrejection', onRejection)
    return () => {
      window.removeEventListener('error', onError)
      window.removeEventListener('unhandledrejection', onRejection)
    }
  }, [])

  /**
   * Importa las citas de Outlook (2 semanas, más la semana pasada con palomita) como tarjetas enlazadas.
   * En modo automático solo usa el token en silencio: si no se puede,
   * no hace nada (nunca redirige al abrir el tablero).
   */
  const runSync = useCallback(async (manual: boolean) => {
    const editor = editorRef.current
    if (!editor) return
    // Las citas importadas no deben caer antes de que la nube haya
    // decidido qué tablero manda: si no, la carga la borraría.
    if (cloudInitRef.current) await cloudInitRef.current
    setSyncBusy(true)
    try {
      const token = manual
        ? await getToken(SCOPES.calendar)
        : await getTokenSilent(SCOPES.calendar)
      if (!token) return
      const events = await fetchUpcomingEvents(token)
      const created = syncCalendarEvents(editor, events)
      if (manual || created > 0) {
        setSyncMsg(
          created > 0
            ? `✓ ${created} cita${created === 1 ? '' : 's'} nueva${created === 1 ? '' : 's'} de Outlook`
            : '✓ Calendario al día',
        )
        window.setTimeout(() => setSyncMsg(null), 6000)
      }
    } catch (e) {
      if (manual) {
        setSyncMsg(
          'No se pudieron traer las citas: ' +
            (e instanceof Error ? e.message : String(e)),
        )
      }
    } finally {
      setSyncBusy(false)
    }
  }, [])

  /**
   * Revisa cada 3 min si OneDrive tiene una versión más nueva del tablero.
   * Si este dispositivo no tiene cambios sin subir, la carga sola; si los
   * tiene, avisa y deja que el usuario decida (cargar la nube descartaría
   * sus cambios locales).
   */
  const checkCloudUpdates = useCallback(async () => {
    const editor = editorRef.current
    if (!editor) return
    try {
      const token = await getTokenSilent(SCOPES.files)
      if (!token) return
      const file = await fetchNewerCloudBoard(token)
      if (!file) {
        return
      }
      if (isCloudDirty()) {
        setCloudUpdate(file)
        return
      }
      editor.loadSnapshot(file.snapshot)
      setCloudMarker(file.savedAt)
      setCloudUpdate(null)
      // Si el salvapantallas está corriendo, su lista de fotos se
      // actualiza sola con la versión nueva: antes quedaba congelada
      // con las fotos que había al arrancar, y una foto agregada desde
      // el teléfono no aparecía hasta salir y volver a entrar.
      if (screensaverOnRef.current) {
        void (async () => {
          const items = await readBoardItems(
            editor,
            await getTokenSilent(SCOPES.files),
          )
          if (screensaverOnRef.current) setScreensaverItems(items)
        })()
      }
      setCloudMsg('✓ Tablero actualizado desde OneDrive')
      window.setTimeout(() => setCloudMsg(null), 6000)
    } catch {
      // Sin red o sin permiso: se reintenta en el próximo sondeo.
    }
  }, [])

  /** Carga la versión de la nube aunque haya cambios locales sin subir. */
  const loadCloudUpdate = useCallback(() => {
    const editor = editorRef.current
    if (!editor || !cloudUpdate) return
    if (
      !window.confirm(
        'Tienes cambios sin subir en este dispositivo. Si cargas la versión de OneDrive, esos cambios se pierden. ¿Cargar de todos modos?',
      )
    )
      return
    editor.loadSnapshot(cloudUpdate.snapshot)
    setCloudMarker(cloudUpdate.savedAt)
    setCloudUpdate(null)
    setCloudMsg('✓ Tablero actualizado desde OneDrive')
    window.setTimeout(() => setCloudMsg(null), 6000)
  }, [cloudUpdate])

  useEffect(() => {
    if (isConfigured()) {
      getAccount()
        .then((acc) => {
          setAccount(acc)
          if (acc && editorRef.current && !autoSyncedRef.current) {
            autoSyncedRef.current = true
            void runSync(false)
          }
        })
        .catch(() => setAccount(null))
    }
  }, [runSync])

  const handleSignIn = async () => {
    setAuthBusy(true)
    try {
      // Redirige a Microsoft; si regresamos aquí es que algo falló.
      await signIn()
    } catch (e) {
      // Mostrar el error en vez de fallar en silencio (diagnóstico).
      window.alert(
        'No se pudo conectar: ' + (e instanceof Error ? e.message : String(e)),
      )
      setAuthBusy(false)
    }
  }

  const handleMount = useCallback(
    (editor: Editor) => {
      editorRef.current = editor
      // El tablero siempre en modo claro, sin importar el tema del sistema
      editor.user.updateUserPreferences({ colorScheme: 'light' })
      // Primero la nube decide qué tablero manda (o deja el local si no
      // hay sesión o permiso): solo después se siembra el GIF, las
      // tarjetas de ejemplo y la importación de citas, para que la
      // carga de la nube no las borre ni el GIF dispare su baja.
      cloudInitRef.current = initCloudBoard(editor, () =>
        getTokenSilent(SCOPES.files),
      )
      void cloudInitRef.current.then((ok) => {
        if (ok) setCloudReady(true)
        setCloudInitDone(true)
        // Sondeo de la nube cada 3 min: trae la versión de OneDrive si
        // otro dispositivo guardó después (sin recargar la página).
        if (pollRef.current === null) {
          pollRef.current = window.setInterval(
            () => void checkCloudUpdates(),
            180000,
          )
        }
        // Muse presente en el tablero, con sus movimientos de siempre.
        ensureMuseGif(editor)
        // Tarjetas de ejemplo solo cuando no hay nube (primer uso sin
        // conexión): si el tablero vino de OneDrive y está vacío, es
        // porque la nube está vacía, y sembrarlas dispararía una subida
        // del tablero casi vacío por encima del bueno.
        if (!ok && editor.getCurrentPageShapes().length === 0) {
          const demo1: UniversalCardShapeProps = {
            w: 212,
            h: 120,
            kind: 'todo',
            title: 'Probar el tablero en la Chromebook',
            body: 'Doble toque en la tarjeta para interactuar con ella.',
            done: false,
          }
          editor.createShape({
            id: createShapeId(),
            type: 'universal-card',
            x: 120,
            y: 120,
            props: { ...demo1, ...fitCardSize(demo1) },
          })
          const demo2: UniversalCardShapeProps = {
            w: 212,
            h: 120,
            kind: 'nota',
            title: 'Las tarjetas son objetos',
            body: 'Su comportamiento lo definen sus datos: cita, goal, idea, correo…',
            done: false,
          }
          editor.createShape({
            id: createShapeId(),
            type: 'universal-card',
            x: 380,
            y: 120,
            props: { ...demo2, ...fitCardSize(demo2) },
          })
        }
        // El guardado automático se conecta DESPUÉS de sembrar el GIF y
        // las tarjetas de ejemplo, para que esa siembra no dispare una
        // subida del tablero casi vacío.
        attachCloudSave(editor, () => getTokenSilent(SCOPES.files), () =>
          setCloudReady(true),
        )
        // Si la cuenta ya se resolvió antes de montar el editor, sincroniza ahora.
        if (!autoSyncedRef.current) {
          getAccount()
            .then((acc) => {
              if (acc && !autoSyncedRef.current) {
                autoSyncedRef.current = true
                void runSync(false)
              }
            })
            .catch(() => undefined)
        }
      })
    },
    [runSync, checkCloudUpdates],
  )

  /** Guarda el tablero en OneDrive ahora mismo (pide el permiso si falta). */
  const handleCloudSave = async () => {
    const editor = editorRef.current
    if (!editor) return
    setCloudBusy(true)
    try {
      const token = await getToken(SCOPES.files)
      const savedAt = await uploadBoardFile(token, editor)
      if (savedAt) {
        setCloudReady(true)
        setCloudMsg('✓ Guardado en OneDrive')
        window.setTimeout(() => setCloudMsg(null), 6000)
        return
      }
      // La subida se rechazó por la protección contra borrados: el
      // tablero local está casi vacío y en OneDrive hay un tablero con
      // contenido. Solo se sube si el usuario lo confirma a propósito.
      if (
        window.confirm(
          'Tu tablero en este dispositivo está casi vacío y en OneDrive hay un tablero con contenido. Si lo subes, el tablero de la nube se borra. ¿Subirlo de todos modos?',
        )
      ) {
        await uploadBoardFile(token, editor, true)
        setCloudReady(true)
        setCloudMsg('✓ Guardado en OneDrive')
        window.setTimeout(() => setCloudMsg(null), 6000)
      } else {
        setCloudMsg('No se subió el tablero vacío a OneDrive')
        window.setTimeout(() => setCloudMsg(null), 6000)
      }
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e)
      // Redirigir a Microsoft para autorizar no es un error: la página
      // regresa ya conectada y la nube se activa sola.
      if (!msg.includes('Redirigiendo')) {
        setCloudMsg('No se pudo guardar en OneDrive: ' + msg)
      }
    } finally {
      setCloudBusy(false)
    }
  }

  /**
   * Baja el tablero guardado en OneDrive y lo carga, forzado por el
   * usuario: si hay cambios sin subir en este dispositivo, se pierden.
   * Si no hay sesión o permiso, pide autorizarlo (igual que ⇧ Nube).
   */
  const handleCloudDownload = async () => {
    const editor = editorRef.current
    if (!editor) return
    setCloudBusy(true)
    try {
      const token = await getToken(SCOPES.files)
      const cloud = await downloadBoardFile(token)
      if (!cloud) {
        setCloudMsg('No hay tablero guardado en OneDrive')
        window.setTimeout(() => setCloudMsg(null), 6000)
        return
      }
      if (isCloudDirty()) {
        if (
          !window.confirm(
            'Tienes cambios sin subir en este dispositivo. Si descargas la versión de OneDrive, esos cambios se pierden. ¿Descargar de todos modos?',
          )
        )
          return
      }
      editor.loadSnapshot(cloud.snapshot)
      setCloudMarker(cloud.savedAt)
      setCloudUpdate(null)
      setCloudReady(true)
      setCloudMsg('✓ Tablero descargado desde OneDrive')
      window.setTimeout(() => setCloudMsg(null), 6000)
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e)
      // Redirigir a Microsoft para autorizar no es un error: la página
      // regresa ya conectada y la nube se activa sola.
      if (!msg.includes('Redirigiendo')) {
        setCloudMsg('No se pudo descargar de OneDrive: ' + msg)
      }
    } finally {
      setCloudBusy(false)
    }
  }

  /**
   * Sube las fotos elegidas a OneDrive (comprimidas) y las pone en el
   * tablero como imágenes, en el centro de la vista. En el teléfono el
   * selector ofrece tomar la foto o elegirla de la galería.
   *
   * Recibe File[] ya copiados: la lista del input se vacía al limpiarlo
   * y leerla después del primer await daba cero archivos.
   */
  const handlePhotoFiles = async (files: File[]) => {
    const editor = editorRef.current
    if (!editor || files.length === 0) return
    setPhotoBusy(true)
    try {
      const token = await getToken(SCOPES.files)
      await ensurePhotosFolder(token)
      const bounds = editor.getViewportPageBounds()
      let added = 0
      let duplicates = 0
      let firstError: string | null = null
      // Huellas de las fotos que ya están en el tablero: la guardada en
      // meta.photoHash si existe; si no, se calcula del src (data URL),
      // así el control también cubre las fotos subidas antes que él.
      const knownHashes = await boardPhotoHashes(editor)
      for (const file of files) {
        // Sin filtro previo por tipo o extensión: se intenta decodificar
        // cada archivo y solo el decodificador decide si es una foto.
        try {
          const { blob, width, height } = await compressPhoto(file)
          // Control de duplicados: si la foto comprimida tiene la misma
          // huella que una ya en el tablero, se salta sin subirla.
          // Si el cálculo falla, se sube igual: el control nunca debe
          // impedir una subida.
          let hash: string | null = null
          try {
            hash = await hashBlob(blob)
          } catch {
            hash = null
          }
          if (hash && knownHashes.has(hash)) {
            duplicates++
            continue
          }
          const path = await uploadPhoto(token, blob, file.name)
          // La foto se guarda en el tablero como data URL: tldraw
          // rechaza las URLs blob: como src y tumba el tablero.
          const src = await blobToDataUrl(blob)
          addPhotoToBoard(
            editor,
            path,
            src,
            width,
            height,
            bounds.center.x,
            bounds.center.y,
            added,
            hash ?? '',
          )
          if (hash) knownHashes.add(hash)
          added++
        } catch (e) {
          // Una foto mala no aborta el resto del lote.
          if (!firstError) firstError = e instanceof Error ? e.message : String(e)
        }
      }
      setCloudReady(true)
      let msg: string
      if (added === 0 && duplicates === 0) {
        msg = firstError
          ? 'No se pudo subir la foto: ' + firstError
          : 'No se pudo agregar ninguna foto: no se reconoció el formato de imagen'
      } else if (added === 0) {
        msg =
          duplicates === 1
            ? 'Esa foto ya está en el tablero'
            : `Esas ${duplicates} fotos ya están en el tablero`
        if (firstError) msg += '; no se pudo subir otra: ' + firstError
      } else if (duplicates === 0) {
        msg =
          added === 1
            ? '✓ Foto guardada en OneDrive'
            : `✓ ${added} fotos guardadas en OneDrive`
      } else {
        msg = `✓ ${added === 1 ? 'Foto guardada' : `${added} fotos guardadas`} en OneDrive; ${
          duplicates === 1 ? '1 ya estaba' : `${duplicates} ya estaban`
        } en el tablero`
      }
      setCloudMsg(msg)
      // Solo el éxito se borra solo: el error se queda hasta tocarlo.
      // El aviso de duplicado también se borra solo si no hubo error.
      if (added > 0 || (duplicates > 0 && !firstError))
        window.setTimeout(() => setCloudMsg(null), 6000)
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e)
      if (!msg.includes('Redirigiendo')) {
        // El error se queda visible hasta tocarlo: el mensaje de 6 s
        // se perdía sin que se alcanzara a leer.
        setCloudMsg('No se pudo subir la foto: ' + msg)
      }
    } finally {
      setPhotoBusy(false)
    }
  }

  /**
   * Sube los videos elegidos a OneDrive (carpeta videos/) y los pone en
   * el tablero como póster, en el centro de la vista. En el teléfono el
   * selector ofrece grabar o elegir de la galería. Los archivos grandes
   * suben por sesión reanudable (la subida simple solo admite 4 MB).
   *
   * Recibe File[] ya copiados, igual que las fotos.
   */
  const handleVideoFiles = async (files: File[]) => {
    const editor = editorRef.current
    if (!editor || files.length === 0) return
    setVideoBusy(true)
    try {
      const token = await getToken(SCOPES.files)
      await ensureVideosFolder(token)
      const bounds = editor.getViewportPageBounds()
      let added = 0
      let duplicates = 0
      let firstError: string | null = null
      const knownHashes = await boardVideoHashes(editor)
      for (const file of files) {
        try {
          const { blob, width, height } = await extractPoster(file)
          let hash: string | null = null
          try {
            hash = await hashBlob(file)
          } catch {
            hash = null
          }
          if (hash && knownHashes.has(hash)) {
            duplicates++
            continue
          }
          const path = await uploadVideo(token, file)
          const posterSrc = await blobToDataUrl(blob)
          addVideoToBoard(
            editor,
            path,
            posterSrc,
            width,
            height,
            bounds.center.x,
            bounds.center.y,
            added,
            hash ?? '',
          )
          if (hash) knownHashes.add(hash)
          added++
        } catch (e) {
          if (!firstError) firstError = e instanceof Error ? e.message : String(e)
        }
      }
      setCloudReady(true)
      let msg: string
      if (added === 0 && duplicates === 0) {
        msg = firstError
          ? 'No se pudo subir el video: ' + firstError
          : 'No se pudo agregar ningún video: no se reconoció el formato'
      } else if (added === 0) {
        msg =
          duplicates === 1
            ? 'Ese video ya está en el tablero'
            : `Esos ${duplicates} videos ya están en el tablero`
        if (firstError) msg += '; no se pudo subir otro: ' + firstError
      } else if (duplicates === 0) {
        msg =
          added === 1
            ? '✓ Video guardado en OneDrive'
            : `✓ ${added} videos guardados en OneDrive`
      } else {
        msg = `✓ ${added === 1 ? 'Video guardado' : `${added} videos guardados`} en OneDrive; ${
          duplicates === 1 ? '1 ya estaba' : `${duplicates} ya estaban`
        } en el tablero`
      }
      setCloudMsg(msg)
      if (added > 0 || (duplicates > 0 && !firstError))
        window.setTimeout(() => setCloudMsg(null), 6000)
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e)
      if (!msg.includes('Redirigiendo')) {
        setCloudMsg('No se pudo subir el video: ' + msg)
      }
    } finally {
      setVideoBusy(false)
    }
  }

  /**
   * Abre el selector de fotos ya guardadas en OneDrive (carpeta fotos/
   * de la app): lista las fotos con miniatura y marca las que ya están
   * en el tablero.
   */
  const handleOpenPicker = async () => {
    const editor = editorRef.current
    if (!editor) return
    setPickerOpen(true)
    setPickerPhotos(null)
    setPickerNote(null)
    setPickerOnBoard(boardPhotoPaths(editor))
    try {
      const token = await getToken(SCOPES.files)
      setPickerPhotos(await listAppPhotos(token))
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e)
      if (!msg.includes('Redirigiendo')) {
        setPickerNote('No se pudo leer OneDrive: ' + msg)
      }
    }
  }

  /**
   * Agrega al tablero una foto elegida del selector de OneDrive: se
   * descarga el archivo ya guardado (no se vuelve a subir) y se aplica
   * el mismo control de duplicados que a las subidas nuevas.
   */
  const handlePickPhoto = async (photo: OneDrivePhoto) => {
    const editor = editorRef.current
    if (!editor) return
    if (pickerOnBoard.has(photo.path)) {
      setPickerNote('Esa foto ya está en el tablero')
      return
    }
    setPickerBusy(photo.path)
    setPickerNote(null)
    try {
      const token = await getToken(SCOPES.files)
      const blob = await downloadPhoto(token, photo.path)
      const hash = await hashBlob(blob).catch(() => null)
      const known = await boardPhotoHashes(editor)
      if (hash && known.has(hash)) {
        setPickerNote('Esa foto ya está en el tablero')
        return
      }
      const bmp = await createImageBitmap(blob)
      const src = await blobToDataUrl(blob)
      const bounds = editor.getViewportPageBounds()
      addPhotoToBoard(
        editor,
        photo.path,
        src,
        bmp.width,
        bmp.height,
        bounds.center.x,
        bounds.center.y,
        0,
        hash ?? '',
      )
      setPickerOnBoard(new Set([...pickerOnBoard, photo.path]))
      setPickerOpen(false)
      setCloudReady(true)
      setCloudMsg('✓ Foto agregada desde OneDrive')
      window.setTimeout(() => setCloudMsg(null), 6000)
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e)
      if (!msg.includes('Redirigiendo')) {
        setPickerNote('No se pudo agregar la foto: ' + msg)
      }
    } finally {
      setPickerBusy(null)
    }
  }

  const handleSignOut = async () => {
    await signOut()
    setAccount(null)
  }

  const barButton: React.CSSProperties = {
    fontSize: 13,
    padding: '6px 10px',
    borderRadius: 8,
    border: '1px solid #ccc',
    background: '#fff',
    cursor: 'pointer',
    flexShrink: 0,
    whiteSpace: 'nowrap',
  }

  return (
    <div style={{ position: 'fixed', inset: 0 }}>
      <Tldraw
        persistenceKey="tablero-de-jaime-v2"
        shapeUtils={shapeUtils}
        onMount={handleMount}
        licenseKey={TLDRAW_LICENSE_KEY ? TLDRAW_LICENSE_KEY : undefined}
        options={{ createTextOnCanvasDoubleClick: false }}
      />
      <div
        style={{
          position: 'fixed',
          top: 12,
          left: 12,
          right: 12,
          zIndex: 300,
          display: 'flex',
          gap: 8,
          alignItems: 'center',
          flexWrap: 'nowrap',
          overflowX: 'auto',
          WebkitOverflowScrolling: 'touch',
          background: 'rgba(255,255,255,0.92)',
          border: '1px solid #ddd',
          borderRadius: 12,
          padding: '8px 10px',
          fontFamily: 'sans-serif',
          boxShadow: '0 2px 8px rgba(0,0,0,0.12)',
        }}
      >
        <button style={barButton} onClick={() => editorRef.current && createCard(editorRef.current, 'todo', 'Nuevo to-do')}>
          + To-do
        </button>
        <button style={barButton} onClick={() => editorRef.current && createCard(editorRef.current, 'cita', 'Nueva cita')}>
          + Cita
        </button>
        <button style={barButton} onClick={() => editorRef.current && createCard(editorRef.current, 'nota', 'Nueva nota')}>
          + Nota
        </button>
        <button style={barButton} onClick={() => editorRef.current && createCard(editorRef.current, 'idea', 'Nueva idea')}>
          + Idea
        </button>
        <button
          style={barButton}
          title="Tu progreso de maratón 2026 hacia la meta 3:45, con gráficas e intervalos"
          onClick={() => editorRef.current && createCard(editorRef.current, 'progreso', 'Mi progreso a 3:45')}
        >
          🏃 Progreso
        </button>
        <button
          style={barButton}
          title="Encuadrar todo el contenido del tablero"
          onClick={() => {
            const ed = editorRef.current
            if (!ed) return
            if (ed.getCurrentPageShapes().length > 0) ed.zoomToFit()
            else ed.resetZoom()
          }}
        >
          🎯 Centrar
        </button>
        <button
          style={barButton}
          title="Abrir el mapa de búsqueda de casas en otra pestaña"
          onClick={() => window.open('https://jasn7980.github.io/Mapa-casas/', '_blank', 'noopener')}
        >
          🗺 Mapa de casas
        </button>
        <button
          style={barButton}
          title="Volver a poner a Muse en el tablero"
          onClick={() => {
            const ed = editorRef.current
            if (ed) restoreMuseGif(ed)
          }}
        >
          🐈‍⬛ Muse
        </button>
        <button
          style={barButton}
          title="Agregar una foto al tablero (se guarda en OneDrive)"
          disabled={photoBusy}
          onClick={() => {
            // Renueva el permiso ANTES de elegir las fotos: si hace
            // falta ir a Microsoft, la redirección pasa ahora y no se
            // pierde la selección (al volver, toca 📷 Foto otra vez).
            void getToken(SCOPES.files).catch(() => {})
            photoInputRef.current?.click()
          }}
        >
          {photoBusy ? 'Subiendo…' : '📷 Foto'}
        </button>
        <button
          style={barButton}
          title="Agregar un video al tablero (se guarda en OneDrive; en el salvapantallas se reproduce entero)"
          disabled={videoBusy}
          onClick={() => {
            // Igual que las fotos: renueva el permiso ANTES de elegir.
            void getToken(SCOPES.files).catch(() => {})
            videoInputRef.current?.click()
          }}
        >
          {videoBusy ? 'Subiendo…' : '📹 Video'}
        </button>
        <button
          style={barButton}
          title="Elegir una foto ya guardada en OneDrive"
          onClick={() => void handleOpenPicker()}
        >
          📂 OneDrive
        </button>
        <select
          style={{ ...barButton, padding: '6px 4px' }}
          title="Salvapantallas: muestra las fotos y videos del tablero tras este tiempo sin actividad"
          value={idleMinutes}
          onChange={(e) => {
            const v = Number(e.target.value)
            setIdleMinutes(v)
            try {
              window.localStorage.setItem('tablero-screensaver-min', String(v))
            } catch {
              // sin almacenamiento: se queda solo en esta sesión
            }
          }}
        >
          <option value={0}>🖼 Apagado</option>
          <option value={1}>🖼 1 min</option>
          <option value={5}>🖼 5 min</option>
          <option value={10}>🖼 10 min</option>
          <option value={30}>🖼 30 min</option>
        </select>
        <input
          ref={photoInputRef}
          type="file"
          accept="image/*"
          multiple
          style={{ display: 'none' }}
          onChange={(e) => {
            // Copiar los archivos AQUÍ, en el mismo gesto: si se limpia
            // el input antes, la lista llega vacía al subir.
            const picked = Array.from(e.target.files ?? [])
            e.target.value = ''
            void handlePhotoFiles(picked)
          }}
        />
        <input
          ref={videoInputRef}
          type="file"
          accept="video/*"
          multiple
          style={{ display: 'none' }}
          onChange={(e) => {
            const picked = Array.from(e.target.files ?? [])
            e.target.value = ''
            void handleVideoFiles(picked)
          }}
        />
        <div style={{ width: 1, flexShrink: 0, alignSelf: 'stretch', background: '#ddd' }} />
        {isConfigured() ? (
          account ? (
            <>
              <span style={{ fontSize: 12, color: '#333', flexShrink: 0, whiteSpace: 'nowrap' }}>☁ {account.username}</span>
              <button
                style={barButton}
                onClick={() => void runSync(true)}
                disabled={syncBusy}
                title="Traer tus citas de Outlook (2 semanas) como tarjetas"
              >
                {syncBusy ? 'Trayendo…' : '⇩ Citas'}
              </button>
              {syncMsg ? (
                <span style={{ fontSize: 12, color: '#2e7d32', maxWidth: 260, flexShrink: 0 }}>{syncMsg}</span>
              ) : null}
              <button
                style={barButton}
                onClick={() => void handleCloudSave()}
                disabled={cloudBusy}
                title="Guardar este tablero en OneDrive ahora (si falta el permiso, te pedirá autorizarlo)"
              >
                {cloudBusy ? 'Guardando…' : '⇧ Nube'}
              </button>
              <button
                style={barButton}
                onClick={() => void handleCloudDownload()}
                disabled={cloudBusy}
                title="Bajar el tablero guardado en OneDrive (si tienes cambios sin subir, se pierden)"
              >
                {cloudBusy ? 'Bajando…' : '⇩ Nube'}
              </button>
              <span style={{ fontSize: 12, color: cloudReady ? '#2e7d32' : '#999', flexShrink: 0, whiteSpace: 'nowrap' }}>
                {cloudReady ? '☁ OneDrive' : '○ este dispositivo'}
              </span>
              {cloudMsg ? (
                <span
                  style={{ fontSize: 12, color: '#2e7d32', maxWidth: 260, flexShrink: 0, cursor: 'pointer' }}
                  title="Toca para ocultar este mensaje"
                  onClick={() => setCloudMsg(null)}
                >
                  {cloudMsg}
                </span>
              ) : null}
              <button style={barButton} onClick={handleSignOut}>
                Salir
              </button>
            </>
          ) : (
            <button style={barButton} onClick={handleSignIn} disabled={authBusy}>
              {authBusy ? 'Conectando…' : 'Conectar con Outlook'}
            </button>
          )
        ) : (
          <span style={{ fontSize: 12, color: '#999' }}>Outlook: falta el Client ID</span>
        )}
        {import.meta.env.VITE_APP_VERSION ? (
          <span style={{ fontSize: 10, color: '#aaa', flexShrink: 0 }} title="Versión del tablero">
            v{import.meta.env.VITE_APP_VERSION}
          </span>
        ) : null}
      </div>
      {cloudInitDone && !cloudReady ? (
        <div
          style={{
            position: 'fixed',
            top: 68,
            left: 12,
            right: 12,
            zIndex: 300,
            display: 'flex',
            gap: 8,
            alignItems: 'center',
            background: '#fff3cd',
            border: '1px solid #e6c200',
            borderRadius: 12,
            padding: '8px 10px',
            fontFamily: 'sans-serif',
            fontSize: 13,
            boxShadow: '0 2px 8px rgba(0,0,0,0.12)',
          }}
        >
          <span>⚠ Sin conexión a OneDrive: los cambios solo se guardan en este dispositivo.</span>
          {isConfigured() ? (
            <button style={barButton} onClick={handleSignIn} disabled={authBusy}>
              {authBusy ? 'Conectando…' : 'Conectar'}
            </button>
          ) : null}
        </div>
      ) : null}
      {cloudUpdate ? (
        <div
          style={{
            position: 'fixed',
            top: cloudInitDone && !cloudReady ? 124 : 68,
            left: 12,
            right: 12,
            zIndex: 300,
            display: 'flex',
            gap: 8,
            alignItems: 'center',
            background: '#e3f2fd',
            border: '1px solid #90caf9',
            borderRadius: 12,
            padding: '8px 10px',
            fontFamily: 'sans-serif',
            fontSize: 13,
            boxShadow: '0 2px 8px rgba(0,0,0,0.12)',
          }}
        >
          <span>Hay una versión más nueva en OneDrive y tienes cambios sin subir aquí.</span>
          <button style={barButton} onClick={loadCloudUpdate}>
            Cargar la de la nube
          </button>
          <button style={barButton} onClick={() => setCloudUpdate(null)}>
            Descartar
          </button>
        </div>
      ) : null}
      {debugError ? (
        <div
          style={{
            position: 'fixed',
            bottom: 12,
            left: 12,
            right: 12,
            zIndex: 400,
            background: '#c62828',
            color: '#fff',
            borderRadius: 8,
            padding: '8px 12px',
            fontFamily: 'monospace',
            fontSize: 12,
          }}
        >
          Error: {debugError}
        </div>
      ) : null}
      {screensaverOn ? (
        <Screensaver
          items={screensaverItems}
          onExit={() => {
            setScreensaverItems([])
            setScreensaverOn(false)
          }}
        />
      ) : null}
      {pickerOpen ? (
        <PhotoPicker
          loading={pickerPhotos === null}
          photos={pickerPhotos ?? []}
          onBoardPaths={pickerOnBoard}
          busyPath={pickerBusy}
          note={pickerNote}
          onPick={(photo) => void handlePickPhoto(photo)}
          onClose={() => setPickerOpen(false)}
        />
      ) : null}
    </div>
  )
}
