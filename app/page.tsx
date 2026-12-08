"use client"

import type React from "react"

import { useState, useRef, useEffect } from "react"
import { Button } from "@/components/ui/button"
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card"
import { Input } from "@/components/ui/input"
import { Label } from "@/components/ui/label"
import { Textarea } from "@/components/ui/textarea"
import { Badge } from "@/components/ui/badge"
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs"
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from "@/components/ui/alert-dialog"
import { toast } from "sonner"
import {
  Upload,
  Play,
  RotateCcw,
  UserX,
  Gift,
  Users,
  Trophy,
  ArrowRight,
  ArrowLeft,
  Maximize,
  Minimize,
  CheckCircle,
} from "lucide-react"
import * as XLSX from "xlsx"

interface Participant {
  id: string
  name: string
}

interface Prize {
  id: string
  name: string
  quantity: number
  remaining: number
}

interface SpinResult {
  participantId: string
  participant: string
  prizeId: string
  prize: string
}

const createId = () => crypto.randomUUID()

const cellText = (value: unknown) => {
  if (value === undefined || value === null) return ""
  return String(value).trim()
}

const parseQuantity = (value: unknown) => {
  if (value === undefined || value === null || value === "") return 1
  const n = Number(value)
  if (Number.isFinite(n) && n > 0) return Math.floor(n)
  return 1
}

const parseManualPrizeLine = (line: string) => {
  const match = line.match(/^(.*?)(?:\s*[,|:]\s*|\s+x\s*)(\d+)\s*$/i)
  if (match && match[1].trim()) {
    return { name: match[1].trim(), quantity: parseQuantity(match[2]) }
  }
  return { name: line, quantity: 1 }
}

const looksLikeHeader = (row: unknown[]) => {
  const first = cellText(row[0]).toLowerCase()
  const second = cellText(row[1]).toLowerCase()
  return (
    first.includes("particip") ||
    first === "nombre" ||
    second.includes("premio") ||
    second.includes("prize")
  )
}

type Step = "data-loading" | "roulette" | "report"

export default function RuletaExcel() {
  const [currentStep, setCurrentStep] = useState<Step>("data-loading")
  const [participants, setParticipants] = useState<Participant[]>([])
  const [prizes, setPrizes] = useState<Prize[]>([])
  const [isSpinning, setIsSpinning] = useState(false)
  const [currentResult, setCurrentResult] = useState<SpinResult | null>(null)
  const [showAbsentDialog, setShowAbsentDialog] = useState(false)
  const [pendingResult, setPendingResult] = useState<SpinResult | null>(null)
  const [manualParticipants, setManualParticipants] = useState("")
  const [manualPrizes, setManualPrizes] = useState("")
  const [rotation, setRotation] = useState(0)
  const [winners, setWinners] = useState<SpinResult[]>([])
  const [isFullscreen, setIsFullscreen] = useState(false)
 

  const canvasRef = useRef<HTMLCanvasElement>(null)
  const fileInputRef = useRef<HTMLInputElement>(null)
  const fullscreenRef = useRef<HTMLDivElement>(null)

  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>) => {
  const file = event.target.files?.[0]
  if (!file) return

  const reader = new FileReader()
  reader.onload = (e) => {
    try {
      const data = new Uint8Array(e.target?.result as ArrayBuffer)
      const workbook = XLSX.read(data, { type: "array" })

      // Leer la primera hoja
      const sheet = workbook.Sheets[workbook.SheetNames[0]]
      const allData = XLSX.utils.sheet_to_json(sheet, { header: 1 }) as string[][]

      console.log("Datos completos del Excel:", allData) // Para debugging

      const rows = allData.filter((row) => row && row.length > 0)
      const dataRows = rows.length > 0 && looksLikeHeader(rows[0]) ? rows.slice(1) : rows

      const newParticipants: Participant[] = dataRows
        .map((row) => cellText(row[0]))
        .filter((name) => name)
        .map((name) => ({ id: createId(), name }))

      const prizeMap = new Map<string, number>()
      for (const row of dataRows) {
        const prizeName = cellText(row[1])
        if (!prizeName) continue
        prizeMap.set(prizeName, (prizeMap.get(prizeName) ?? 0) + parseQuantity(row[2]))
      }

      const newPrizes: Prize[] = Array.from(prizeMap.entries()).map(([name, quantity]) => ({
        id: createId(),
        name,
        quantity,
        remaining: quantity,
      }))

      setParticipants(newParticipants)
      setPrizes(newPrizes)

      const totalPrizeUnits = newPrizes.reduce((sum, prize) => sum + prize.quantity, 0)
      toast.success(
        `Archivo cargado: ${newParticipants.length} participantes y ${newPrizes.length} premios (${totalPrizeUnits} unidades).`,
      )
    } catch (error) {
      console.error("Error al procesar archivo:", error)
      toast.error("Error al leer el archivo. Asegúrate de que sea un archivo Excel válido.")
    }
  }
  reader.readAsArrayBuffer(file)
}

  const handleManualInput = () => {
    const newParticipants = manualParticipants
      .split("\n")
      .map((name) => name.trim())
      .filter((name) => name)
      .map((name) => ({ id: createId(), name }))

    const newPrizes = manualPrizes
      .split("\n")
      .map((prize) => prize.trim())
      .filter((prize) => prize)
      .map((line) => {
        const parsed = parseManualPrizeLine(line)
        return {
          id: createId(),
          name: parsed.name,
          quantity: parsed.quantity,
          remaining: parsed.quantity,
        }
      })

    setParticipants((prev) => [...prev, ...newParticipants])
    setPrizes((prev) => [...prev, ...newPrizes])

    setManualParticipants("")
    setManualPrizes("")

    toast.success(`${newParticipants.length} participantes y ${newPrizes.length} premios agregados manualmente.`)
  }

  const removeParticipant = (id: string) => {
    setParticipants((prev) => prev.filter((p) => p.id !== id))
  }

  const drawRoulette = () => {
    const canvas = canvasRef.current
    if (!canvas) return

    const ctx = canvas.getContext("2d")
    if (!ctx) return

    const centerX = canvas.width / 2
    const centerY = canvas.height / 2
    const radius = Math.min(centerX, centerY) - 10

    ctx.clearRect(0, 0, canvas.width, canvas.height)

    const availableParticipants = participants
    const availablePrizes = prizes.filter((p) => p.remaining > 0)

    if (availableParticipants.length === 0 || availablePrizes.length === 0) return

    const totalSegments = availableParticipants.length
    const anglePerSegment = (2 * Math.PI) / totalSegments

    // Dibujar segmentos
    for (let i = 0; i < totalSegments; i++) {
      const startAngle = i * anglePerSegment + (rotation * Math.PI) / 180
      const endAngle = (i + 1) * anglePerSegment + (rotation * Math.PI) / 180

      ctx.beginPath()
      ctx.moveTo(centerX, centerY)
      ctx.arc(centerX, centerY, radius, startAngle, endAngle)
      ctx.closePath()

      // Colores alternados más vibrantes
      const colors = ["#3b82f6", "#ef4444", "#10b981", "#f59e0b", "#8b5cf6", "#06b6d4"]
      ctx.fillStyle = colors[i % colors.length]
      ctx.fill()
      ctx.strokeStyle = "#ffffff"
      ctx.lineWidth = 3
      ctx.stroke()

      // Texto del participante
      const textAngle = startAngle + anglePerSegment / 2
      const textX = centerX + Math.cos(textAngle) * (radius * 0.7)
      const textY = centerY + Math.sin(textAngle) * (radius * 0.7)

      ctx.save()
      ctx.translate(textX, textY)
      ctx.rotate(textAngle + Math.PI / 2)
      ctx.fillStyle = "#ffffff"
      ctx.font = isFullscreen ? "bold 16px Arial" : "bold 12px Arial"
      ctx.textAlign = "center"
      ctx.fillText(availableParticipants[i].name, 0, 0)
      ctx.restore()
    }

    // Flecha indicadora más grande
    const arrowSize = isFullscreen ? 25 : 15
    ctx.beginPath()
    ctx.moveTo(centerX + radius + 5, centerY)
    ctx.lineTo(centerX + radius + arrowSize, centerY - arrowSize / 2)
    ctx.lineTo(centerX + radius + arrowSize, centerY + arrowSize / 2)
    ctx.closePath()
    ctx.fillStyle = "#000000"
    ctx.fill()
    ctx.strokeStyle = "#ffffff"
    ctx.lineWidth = 2
    ctx.stroke()
  }

  const spin = () => {
    const availableParticipants = participants
    const availablePrizes = prizes.filter((p) => p.remaining > 0)

    if (availableParticipants.length === 0) {
      toast.error("No hay participantes disponibles. Agrega participantes para continuar.")
      return
    }

    if (availablePrizes.length === 0) {
      toast.error("No hay premios disponibles. Agrega más premios para continuar.")
      return
    }

    setIsSpinning(true)

    // Animación de giro
    const spinDuration = 4000
    const finalRotation = rotation + 1800 + Math.random() * 1080

    const startTime = Date.now()
    const animate = () => {
      const elapsed = Date.now() - startTime
      const progress = Math.min(elapsed / spinDuration, 1)

      // Easing function más suave
      const easeOut = 1 - Math.pow(1 - progress, 4)
      const currentRotation = rotation + (finalRotation - rotation) * easeOut

      setRotation(currentRotation)

      if (progress < 1) {
        requestAnimationFrame(animate)
      } else {
        // Determinar ganador
        const normalizedRotation = (360 - (currentRotation % 360)) % 360
        const segmentAngle = 360 / availableParticipants.length
        const winnerIndex = Math.min(
          Math.floor(normalizedRotation / segmentAngle),
          availableParticipants.length - 1,
        )

        const winner = availableParticipants[winnerIndex]
        const totalUnits = availablePrizes.reduce((sum, prize) => sum + prize.remaining, 0)
        let pick = Math.random() * totalUnits
        let selectedPrize = availablePrizes[availablePrizes.length - 1]
        for (const prize of availablePrizes) {
          pick -= prize.remaining
          if (pick <= 0) {
            selectedPrize = prize
            break
          }
        }

        const result: SpinResult = {
          participantId: winner.id,
          participant: winner.name,
          prizeId: selectedPrize.id,
          prize: selectedPrize.name,
        }

        setPendingResult(result)
        setShowAbsentDialog(true)
        setIsSpinning(false)
      }
    }

    requestAnimationFrame(animate)
  }

  const confirmResult = () => {
    if (!pendingResult) return

    setPrizes((prev) =>
      prev.map((p) =>
        p.id === pendingResult.prizeId && p.remaining > 0 ? { ...p, remaining: p.remaining - 1 } : p,
      ),
    )
    setParticipants((prev) => prev.filter((p) => p.id !== pendingResult.participantId))

    setCurrentResult(pendingResult)
    setWinners((prev) => [...prev, pendingResult])

    setPendingResult(null)
    setShowAbsentDialog(false)

    toast.success(`¡${pendingResult.participant} ganó ${pendingResult.prize}!`)
  }

  const rejectResult = () => {
    if (!pendingResult) return

    setParticipants((prev) => prev.filter((p) => p.id !== pendingResult.participantId))

    setPendingResult(null)
    setShowAbsentDialog(false)

    toast.info(`${pendingResult.participant} fue retirado de la lista. El premio sigue disponible.`)
  }

  const toggleFullscreen = () => {
    if (!isFullscreen) {
      if (fullscreenRef.current?.requestFullscreen) {
        fullscreenRef.current.requestFullscreen()
      }
    } else {
      if (document.exitFullscreen) {
        document.exitFullscreen()
      }
    }
  }

  const reset = () => {
    setParticipants([])
    setPrizes([])
    setCurrentResult(null)
    setRotation(0)
    setWinners([])
    setCurrentStep("data-loading")
    setIsFullscreen(false)

    toast.info("Aplicación reiniciada. Volviendo al paso de carga de datos.")
  }

  const downloadReport = () => {
    const reportData = [
      ["Participante", "Premio", "Orden de Sorteo"],
      ...winners.map((winner, index) => [winner.participant, winner.prize, (index + 1).toString()]),
    ]

    const ws = XLSX.utils.aoa_to_sheet(reportData)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, "Reporte de Ganadores")

    const fileName = `reporte_ganadores_${new Date().toISOString().split("T")[0]}.xlsx`
    XLSX.writeFile(wb, fileName)

    toast.success(`Reporte ${fileName} descargado exitosamente.`)
  }

  useEffect(() => {
    drawRoulette()
  }, [participants, prizes, rotation, isFullscreen])

  useEffect(() => {
    const handleFullscreenChange = () => {
      setIsFullscreen(!!document.fullscreenElement)
    }

    document.addEventListener("fullscreenchange", handleFullscreenChange)
    return () => document.removeEventListener("fullscreenchange", handleFullscreenChange)
  }, [])

  const availableParticipants = participants
  const remainingPrizeUnits = prizes.reduce((sum, prize) => sum + prize.remaining, 0)
  const canProceedToRoulette = participants.length > 0 && remainingPrizeUnits > 0

  // Paso 1: Carga de datos
  if (currentStep === "data-loading") {
    return (
      <div className="container mx-auto p-6 max-w-4xl">
        <div className="text-center mb-8">
          <h1 className="text-4xl font-bold mb-2">🎰 Ruleta de Premios</h1>
          <p className="text-muted-foreground">Paso 1: Carga de participantes y premios</p>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
          {/* Carga de datos */}
          <Card>
            <CardHeader>
              <CardTitle className="flex items-center gap-2">
                <Upload className="h-5 w-5" />
                Cargar Datos
              </CardTitle>
              <CardDescription>Sube un archivo Excel o agrega datos manualmente</CardDescription>
            </CardHeader>
            <CardContent>
              <Tabs defaultValue="excel" className="w-full">
                <TabsList className="grid w-full grid-cols-2">
                  <TabsTrigger value="excel">Excel</TabsTrigger>
                  <TabsTrigger value="manual">Manual</TabsTrigger>
                </TabsList>

                <TabsContent value="excel" className="space-y-4">
                  <div>
                    <Label htmlFor="excel-file">Archivo Excel</Label>
                    <Input
                      id="excel-file"
                      type="file"
                      accept=".xlsx,.xls"
                      ref={fileInputRef}
                      onChange={handleFileUpload}
                      className="mt-1"
                    />
                    <p className="text-xs text-muted-foreground mt-1">
                      Columna A: participantes. Columna B: premios. Columna C: cantidad (opcional, 1 si se omite).
                    </p>
                  </div>
                </TabsContent>

                <TabsContent value="manual" className="space-y-4">
                  <div>
                    <Label htmlFor="participants">Participantes (uno por línea)</Label>
                    <Textarea
                      id="participants"
                      placeholder="Juan Pérez&#10;María García&#10;Carlos López"
                      value={manualParticipants}
                      onChange={(e) => setManualParticipants(e.target.value)}
                      className="mt-1"
                      rows={4}
                    />
                  </div>
                  <div>
                    <Label htmlFor="prizes">Premios (uno por línea, cantidad opcional)</Label>
                    <Textarea
                      id="prizes"
                      placeholder="Tablet, 3&#10;Auriculares, 2&#10;Gift Card $50"
                      value={manualPrizes}
                      onChange={(e) => setManualPrizes(e.target.value)}
                      className="mt-1"
                      rows={4}
                    />
                  </div>
                  <Button onClick={handleManualInput} className="w-full">
                    Agregar Datos
                  </Button>
                </TabsContent>
              </Tabs>
            </CardContent>
          </Card>

          {/* Vista previa de datos */}
          <div className="space-y-6">
            {/* Participantes */}
            <Card>
              <CardHeader>
                <CardTitle className="flex items-center gap-2">
                  <Users className="h-5 w-5" />
                  Participantes ({participants.length})
                </CardTitle>
              </CardHeader>
              <CardContent>
                {participants.length > 0 ? (
                  <div className="space-y-2 max-h-48 overflow-y-auto">
                    {participants.map((participant) => (
                      <div key={participant.id} className="flex items-center justify-between p-2 rounded border">
                        <span>{participant.name}</span>
                        <Button size="sm" variant="destructive" onClick={() => removeParticipant(participant.id)}>
                          <UserX className="h-3 w-3" />
                        </Button>
                      </div>
                    ))}
                  </div>
                ) : (
                  <p className="text-muted-foreground text-center py-4">No hay participantes cargados</p>
                )}
              </CardContent>
            </Card>

            {/* Premios */}
            <Card>
              <CardHeader>
                <CardTitle className="flex items-center gap-2">
                  <Gift className="h-5 w-5" />
                  Premios ({remainingPrizeUnits})
                </CardTitle>
              </CardHeader>
              <CardContent>
                {prizes.length > 0 ? (
                  <div className="space-y-2 max-h-48 overflow-y-auto">
                    {prizes.map((prize) => (
                      <div key={prize.id} className="flex items-center justify-between p-2 rounded border gap-2">
                        <span>{prize.name}</span>
                        <Badge variant={prize.remaining > 0 ? "default" : "secondary"}>
                          {prize.remaining}/{prize.quantity}
                        </Badge>
                      </div>
                    ))}
                  </div>
                ) : (
                  <p className="text-muted-foreground text-center py-4">No hay premios cargados</p>
                )}
              </CardContent>
            </Card>
          </div>
        </div>

        {/* Botón para continuar */}
        <div className="mt-8 text-center">
          <Button
            onClick={() => setCurrentStep("roulette")}
            disabled={!canProceedToRoulette}
            size="lg"
            className="px-8"
          >
            Continuar a la Ruleta
            <ArrowRight className="h-4 w-4 ml-2" />
          </Button>
          {!canProceedToRoulette && (
            <p className="text-sm text-muted-foreground mt-2">
              Necesitas al menos 1 participante y 1 premio para continuar
            </p>
          )}
        </div>
      </div>
    )
  }

  // Paso 2: Ruleta
  if (currentStep === "roulette") {
    return (
      <div ref={fullscreenRef} className={isFullscreen ? "bg-black text-white" : ""}>
        <div
          className={`container mx-auto p-6 ${isFullscreen ? "h-screen flex flex-col justify-center" : "max-w-6xl"}`}
        >
          {!isFullscreen && (
            <div className="text-center mb-8">
              <h1 className="text-4xl font-bold mb-2">🎰 Ruleta de Premios</h1>
              <p className="text-muted-foreground">Paso 2: ¡Hora del sorteo!</p>
            </div>
          )}

          <div className={`grid ${isFullscreen ? "grid-cols-1" : "grid-cols-1 lg:grid-cols-3"} gap-6`}>
            {/* Panel de control - Solo visible cuando no está en pantalla completa */}
            {!isFullscreen && (
              <div className="lg:col-span-1 space-y-6">
                <Card>
                  <CardHeader>
                    <CardTitle className="flex items-center gap-2">
                      <Users className="h-5 w-5" />
                      Estadísticas
                    </CardTitle>
                  </CardHeader>
                  <CardContent className="space-y-3">
                    <div className="flex justify-between">
                      <span>Participantes presentes:</span>
                      <Badge variant="secondary">{availableParticipants.length}</Badge>
                    </div>
                    <div className="flex justify-between">
                      <span>Premios disponibles:</span>
                      <Badge variant="secondary">{remainingPrizeUnits}</Badge>
                    </div>
                    <div className="flex justify-between">
                      <span>Premios asignados:</span>
                      <Badge variant="secondary">{winners.length}</Badge>
                    </div>
                  </CardContent>
                </Card>

                <Card>
                  <CardHeader>
                    <CardTitle>Controles</CardTitle>
                  </CardHeader>
                  <CardContent className="space-y-3">
                    <Button
                      onClick={spin}
                      disabled={isSpinning || availableParticipants.length === 0 || remainingPrizeUnits === 0}
                      className="w-full"
                      size="lg"
                    >
                      <Play className="h-4 w-4 mr-2" />
                      {isSpinning ? "Girando..." : "Girar Ruleta"}
                    </Button>

                    <Button onClick={toggleFullscreen} variant="outline" className="w-full">
                      <Maximize className="h-4 w-4 mr-2" />
                      Pantalla Completa
                    </Button>

                    <Button
                      onClick={() => setCurrentStep("report")}
                      variant="outline"
                      className="w-full"
                      disabled={winners.length === 0}
                    >
                      <Trophy className="h-4 w-4 mr-2" />
                      Ver Reporte
                    </Button>

                    <Button onClick={() => setCurrentStep("data-loading")} variant="outline" className="w-full">
                      <ArrowLeft className="h-4 w-4 mr-2" />
                      Volver a Datos
                    </Button>
                  </CardContent>
                </Card>
              </div>
            )}

            {/* Ruleta */}
            <div
              className={`${isFullscreen ? "col-span-1" : "lg:col-span-2"} flex flex-col items-center justify-center`}
            >
              <Card className={isFullscreen ? "bg-transparent border-none shadow-none" : ""}>
                <CardHeader className={isFullscreen ? "text-center" : ""}>
                  <CardTitle className={`text-center ${isFullscreen ? "text-6xl text-white mb-8" : ""}`}>
                    {isFullscreen ? "🎰 RULETA DE PREMIOS" : "Ruleta"}
                  </CardTitle>
                </CardHeader>
                <CardContent className="flex flex-col items-center">
                  <canvas
                    ref={canvasRef}
                    width={isFullscreen ? 500 : 400}
                    height={isFullscreen ? 500 : 400}
                    className="border rounded-full shadow-lg"
                  />

                  {isFullscreen && (
                    <div className="mt-8 space-y-4">
                      <Button
                        onClick={spin}
                        disabled={isSpinning || availableParticipants.length === 0 || remainingPrizeUnits === 0}
                        size="lg"
                        className="px-12 py-6 text-2xl"
                      >
                        <Play className="h-8 w-8 mr-4" />
                        {isSpinning ? "GIRANDO..." : "GIRAR RULETA"}
                      </Button>

                      <div className="flex gap-4">
                        <Button onClick={toggleFullscreen} variant="outline" size="lg">
                          <Minimize className="h-6 w-6 mr-2" />
                          Salir de Pantalla Completa
                        </Button>
                      </div>
                    </div>
                  )}
                </CardContent>
              </Card>

              {currentResult && !isFullscreen && (
                <Card className="mt-6 w-full max-w-md">
                  <CardHeader>
                    <CardTitle className="flex items-center gap-2 text-center">
                      <Trophy className="h-5 w-5" />
                      ¡Último Ganador!
                    </CardTitle>
                  </CardHeader>
                  <CardContent className="text-center">
                    <p className="text-lg font-semibold">{currentResult.participant}</p>
                    <p className="text-muted-foreground">ganó</p>
                    <p className="text-xl font-bold text-primary">{currentResult.prize}</p>
                  </CardContent>
                </Card>
              )}
            </div>
          </div>

          {/* Resultado en pantalla completa */}
          {currentResult && isFullscreen && (
            <div className="mt-8 text-center">
              <div className="bg-white/10 backdrop-blur-sm rounded-lg p-8">
                <h2 className="text-4xl font-bold text-yellow-400 mb-4">¡GANADOR!</h2>
                <p className="text-3xl font-semibold text-white mb-2">{currentResult.participant}</p>
                <p className="text-xl text-gray-300 mb-2">ganó</p>
                <p className="text-4xl font-bold text-green-400">{currentResult.prize}</p>
              </div>
            </div>
          )}
        </div>

        {/* Dialog para confirmar resultado - Funciona en pantalla completa */}
        <AlertDialog open={showAbsentDialog} onOpenChange={setShowAbsentDialog}>
          <AlertDialogContent className={isFullscreen ? "max-w-4xl p-12 bg-black/90 border-white/20 text-white" : ""}>
            <AlertDialogHeader>
              <AlertDialogTitle className={isFullscreen ? "text-4xl text-center mb-6" : ""}>
                {isFullscreen ? "🤔 VERIFICACIÓN DE PARTICIPANTE" : "¿El participante está presente?"}
              </AlertDialogTitle>
              <AlertDialogDescription className={isFullscreen ? "text-2xl text-center text-gray-200" : ""}>
                {pendingResult && (
                  <>
                    <div className={isFullscreen ? "space-y-4" : ""}>
                      <div className={isFullscreen ? "text-3xl font-bold text-yellow-400" : ""}>
                        <strong>{pendingResult.participant}</strong>
                      </div>
                      <div className={isFullscreen ? "text-xl" : ""}>ha sido seleccionado para ganar</div>
                      <div className={isFullscreen ? "text-3xl font-bold text-green-400" : ""}>
                        <strong>{pendingResult.prize}</strong>
                      </div>
                      <div className={isFullscreen ? "text-xl mt-8" : "mt-4"}>
                        ¿Está presente para recibir el premio?
                      </div>
                    </div>
                  </>
                )}
              </AlertDialogDescription>
            </AlertDialogHeader>
            <AlertDialogFooter className={isFullscreen ? "flex gap-8 justify-center mt-8" : ""}>
              <AlertDialogCancel
                onClick={rejectResult}
                className={
                  isFullscreen ? "px-12 py-6 text-2xl bg-red-600 hover:bg-red-700 text-white border-red-600" : ""
                }
              >
                {isFullscreen ? "❌ NO ESTÁ PRESENTE" : "No está presente"}
              </AlertDialogCancel>
              <AlertDialogAction
                onClick={confirmResult}
                className={isFullscreen ? "px-12 py-6 text-2xl bg-green-600 hover:bg-green-700" : ""}
              >
                {isFullscreen ? "✅ SÍ, ESTÁ PRESENTE" : "Sí, está presente"}
              </AlertDialogAction>
            </AlertDialogFooter>
          </AlertDialogContent>
        </AlertDialog>
      </div>
    )
  }

  // Paso 3: Reporte
  if (currentStep === "report") {
    return (
      <div className="container mx-auto p-6 max-w-6xl">
        <div className="text-center mb-8">
          <h1 className="text-4xl font-bold mb-2">📊 Reporte Final</h1>
          <p className="text-muted-foreground">Paso 3: Resultados del sorteo</p>
        </div>

        {winners.length > 0 ? (
          <div className="space-y-6">
            {/* Estadísticas del reporte */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <Card>
                <CardContent className="text-center p-6">
                  <div className="text-3xl font-bold text-primary mb-2">{winners.length}</div>
                  <div className="text-sm text-muted-foreground">Sorteos Realizados</div>
                </CardContent>
              </Card>
              <Card>
                <CardContent className="text-center p-6">
                  <div className="text-3xl font-bold text-green-600 mb-2">
                    {new Set(winners.map((w) => w.participant)).size}
                  </div>
                  <div className="text-sm text-muted-foreground">Participantes Ganadores</div>
                </CardContent>
              </Card>
              <Card>
                <CardContent className="text-center p-6">
                  <div className="text-3xl font-bold text-blue-600 mb-2">{remainingPrizeUnits}</div>
                  <div className="text-sm text-muted-foreground">Premios Restantes</div>
                </CardContent>
              </Card>
            </div>

            {/* Tabla de ganadores */}
            <Card>
              <CardHeader>
                <CardTitle>Lista de Ganadores</CardTitle>
              </CardHeader>
              <CardContent>
                <div className="border rounded-lg overflow-hidden">
                  <table className="w-full">
                    <thead className="bg-muted">
                      <tr>
                        <th className="text-left p-3 font-semibold">#</th>
                        <th className="text-left p-3 font-semibold">Participante</th>
                        <th className="text-left p-3 font-semibold">Premio</th>
                        <th className="text-left p-3 font-semibold">Estado</th>
                      </tr>
                    </thead>
                    <tbody>
                      {winners.map((winner, index) => (
                        <tr key={index} className={index % 2 === 0 ? "bg-background" : "bg-muted/50"}>
                          <td className="p-3 font-mono">{index + 1}</td>
                          <td className="p-3 font-medium">{winner.participant}</td>
                          <td className="p-3">{winner.prize}</td>
                          <td className="p-3">
                            <Badge variant="default" className="flex items-center gap-1 w-fit">
                              <CheckCircle className="h-3 w-3" />
                              Ganador
                            </Badge>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </CardContent>
            </Card>

            {/* Controles */}
            <div className="flex flex-wrap gap-4 justify-center">
              <Button onClick={downloadReport} size="lg">
                <Upload className="h-4 w-4 mr-2" />
                Descargar Reporte Excel
              </Button>
              <Button onClick={() => setCurrentStep("roulette")} variant="outline" size="lg">
                <ArrowLeft className="h-4 w-4 mr-2" />
                Volver a la Ruleta
              </Button>
              <Button onClick={reset} variant="destructive" size="lg">
                <RotateCcw className="h-4 w-4 mr-2" />
                Reiniciar Todo
              </Button>
            </div>
          </div>
        ) : (
          <div className="text-center py-12">
            <Trophy className="h-16 w-16 text-muted-foreground mx-auto mb-4" />
            <h3 className="text-xl font-semibold mb-2">No hay sorteos realizados</h3>
            <p className="text-muted-foreground mb-6">Realiza algunos sorteos para ver el reporte</p>
            <Button onClick={() => setCurrentStep("roulette")} size="lg">
              <ArrowLeft className="h-4 w-4 mr-2" />
              Ir a la Ruleta
            </Button>
          </div>
        )}
      </div>
    )
  }

  return null
}