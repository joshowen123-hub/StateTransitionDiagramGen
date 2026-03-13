/* global PowerPoint */
import {
    computeLayout, computeEdgeRoutes, nodeH,
    PAD, LABEL_W, NODE_W,
} from '../../extension/src/core'
import type { Layout } from '../../extension/src/core'

// Standard widescreen PowerPoint slide dimensions in points
const SLIDE_W = 960
const SLIDE_H = 540

/** Map exit/entry (x, y) fraction to Office JS connection site index (0=top,1=right,2=bottom,3=left) */
function connSite(x: number, y: number): number {
    if (y === 0) return 0
    if (x === 1) return 1
    if (y === 1) return 2
    return 3
}

export async function drawDiagram(buffer: ArrayBuffer): Promise<string[]> {
    const layout = await computeLayout(buffer)
    const {
        actorArr, statusArr, nodePos,
        laneHeights, laneTops, laneAreaH,
        endpointStatuses, diagramW, diagramH, log,
    } = layout

    // Scale to fit the slide with a small margin, centred
    const margin = 20
    const scale = Math.min((SLIDE_W - margin * 2) / diagramW, (SLIDE_H - margin * 2) / diagramH)
    const offX = (SLIDE_W - diagramW * scale) / 2
    const offY = (SLIDE_H - diagramH * scale) / 2
    const sc  = (v: number) => Math.round(v * scale * 100) / 100
    const sx  = (v: number) => offX + sc(v)
    const sy  = (v: number) => offY + sc(v)

    await PowerPoint.run(async (context: PowerPoint.RequestContext) => {
        // Add a fresh slide at the end
        context.presentation.slides.add()
        await context.sync()

        const slides = context.presentation.slides
        slides.load('items')
        await context.sync()
        const slide = slides.items[slides.items.length - 1]

        const shapeMap = new Map<string, PowerPoint.Shape>()

        // ── Swimlane backgrounds ──────────────────────────────────────────────
        for (let i = 0; i < actorArr.length; i++) {
            const bg = slide.shapes.addGeometricShape('rectangle', {
                left: sx(PAD), top: sy(laneTops[i]),
                width: sc(diagramW), height: sc(laneHeights[i]),
            })
            bg.fill.setSolidColor('f5f5f5')
            bg.lineFormat.color = '666666'
            bg.lineFormat.weight = 0.75

            const labelBg = slide.shapes.addGeometricShape('rectangle', {
                left: sx(PAD), top: sy(laneTops[i]),
                width: sc(LABEL_W), height: sc(laneHeights[i]),
            })
            labelBg.fill.setSolidColor('e8e8e8')
            labelBg.lineFormat.color = '666666'
            labelBg.lineFormat.weight = 0.75

            // Rotated label — add as a text box then rotate
            const lh = sc(laneHeights[i]), lw = sc(LABEL_W)
            const labelShape = slide.shapes.addTextBox(actorArr[i], {
                left: sx(PAD) + lw / 2 - lh / 2,
                top:  sy(laneTops[i]) + lh / 2 - lw / 2,
                width: lh, height: lw,
            })
            labelShape.rotation = 270
            labelShape.lineFormat.visible = false
            labelShape.fill.transparency = 1
            const tf = labelShape.textFrame
            tf.textRange.text = actorArr[i]
            tf.textRange.paragraphFormat.horizontalAlignment = 'center'
            tf.textRange.font.bold = true
            tf.textRange.font.size = Math.max(8, Math.round(12 * scale))
            tf.textRange.font.color = '333333'
            tf.textRange.font.name = 'Arial'
            tf.verticalAlignment = 'middleCentered'
        }

        // ── Endpoint area (dashed border) ─────────────────────────────────────
        if (endpointStatuses.length > 0) {
            const ep = slide.shapes.addGeometricShape('rectangle', {
                left: sx(PAD), top: sy(PAD + laneAreaH),
                width: sc(diagramW), height: sc(layout.ENDPOINT_H),
            })
            ep.fill.transparency = 1
            ep.lineFormat.color = 'cccccc'
            ep.lineFormat.weight = 0.75
            ep.lineFormat.dashStyle = 'dash'
        }

        // ── Status nodes ──────────────────────────────────────────────────────
        for (const status of statusArr) {
            const pos = nodePos.get(status)
            if (!pos) continue
            const h = nodeH(status)

            const shape = slide.shapes.addGeometricShape('roundRectangle', {
                left: sx(PAD + pos.ax), top: sy(pos.ay),
                width: sc(NODE_W), height: sc(h),
            })
            shape.name = status
            shape.fill.setSolidColor('1F3864')
            shape.lineFormat.visible = false

            const tf = shape.textFrame
            tf.wordWrap = true
            tf.verticalAlignment = 'middleCentered'
            tf.textRange.text = status.replace(/\n/g, '\r\n')
            tf.textRange.paragraphFormat.horizontalAlignment = 'center'
            tf.textRange.font.bold = true
            tf.textRange.font.size = Math.max(7, Math.round(11 * scale))
            tf.textRange.font.color = 'ffffff'
            tf.textRange.font.name = 'Arial'

            shapeMap.set(status, shape)
        }

        await context.sync()

        // ── Connectors ────────────────────────────────────────────────────────
        for (const route of computeEdgeRoutes(layout)) {
            const { srcStatus, tgtStatus, isBidi, exitX, exitY, entryX, entryY } = route
            const srcShape = shapeMap.get(srcStatus)
            const tgtShape = shapeMap.get(tgtStatus)
            if (!srcShape || !tgtShape) continue

            const sPos = nodePos.get(srcStatus)!, tPos = nodePos.get(tgtStatus)!
            const sh = nodeH(srcStatus), th = nodeH(tgtStatus)

            const conn = slide.shapes.addLine('elbow', {
                beginLeft: sx(PAD + sPos.ax + exitX  * NODE_W),
                beginTop:  sy(sPos.ay + exitY  * sh),
                endLeft:   sx(PAD + tPos.ax + entryX * NODE_W),
                endTop:    sy(tPos.ay + entryY * th),
            })
            conn.lineFormat.color = '1F3864'
            conn.lineFormat.weight = 2
            conn.lineFormat.endArrowheadStyle   = 'triangle'
            conn.lineFormat.beginArrowheadStyle = isBidi ? 'triangle' : 'none'

            conn.connectBeginShape(srcShape, connSite(exitX,  exitY))
            conn.connectEndShape(tgtShape,   connSite(entryX, entryY))
        }

        await context.sync()
    })

    return log
}
