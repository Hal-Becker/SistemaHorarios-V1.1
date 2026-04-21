using Microsoft.AspNetCore.Mvc;
using Microsoft.EntityFrameworkCore;
using SistemaHorarios.Infrastructure;
using SistemaHorarios.Domain;
using SistemaHorarios.API.DTOs;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;


[ApiController]
[Route("api/[controller]")]
public class ScheduleController : ControllerBase
{
    private readonly ApplicationDbContext _context;

    public ScheduleController(ApplicationDbContext context)
    {
        _context = context;
    }

    [HttpGet]
    public async Task<IActionResult> GetSchedule()
    {
        var horarios = await _context.Horarios
            .Include(h => h.Docente)
            .Include(h => h.Asignatura)
            .Include(h => h.Aula)
            .Include(h => h.Grupo)
            .Select(h => new HorarioDto
            {
                IdHorario = h.IdHorario,
                DiaSemana = h.DiaSemana,
                HoraInicio = h.HoraInicio,
                HoraFin = h.HoraFin,
                Docente = new DocenteDto
                {
                    IdDocente = h.Docente.IdDocente,
                    Nombre = h.Docente.Nombre
                },
                Asignatura = new AsignaturaDto
                {
                    IdAsignatura = h.Asignatura.IdAsignatura,
                    Nombre = h.Asignatura.Nombre
                },
                Aula = new AulaDto
                {
                    IdAula = h.Aula.IdAula,
                    Nombre = h.Aula.Nombre
                },
                Grupo = new GrupoDto
                {
                    IdGrupo = h.Grupo.IdGrupo,
                    Nombre = h.Grupo.Nombre
                }
            })
            .ToListAsync();

        return Ok(horarios);
    }

    [HttpPost]
    public async Task<IActionResult> Create(Horario horario)
    {
        //Validación de horas
        if (horario.HoraFin <= horario.HoraInicio)
            return BadRequest("La hora fin debe ser mayor que la hora inicio.");

        //Conflicto Docente
        var conflictoDocente = await _context.Horarios.AnyAsync(h =>
        h.DiaSemana == horario.DiaSemana &&
        h.HoraInicio < horario.HoraFin &&
        horario.HoraInicio < h.HoraFin &&
        (h.IdDocente == horario.IdDocente ||
         h.IdAula == horario.IdAula)
    );

        if (conflictoDocente)
            return BadRequest("El docente ya tiene una clase en ese horario.");

        //Conflicto Aula
        var conflictoAula = await _context.Horarios.AnyAsync(h =>
            h.DiaSemana == horario.DiaSemana &&
            h.HoraInicio < horario.HoraFin &&
            horario.HoraInicio < h.HoraFin &&
            h.IdAula == horario.IdAula);

        if (conflictoAula)
            return BadRequest("El aula ya está ocupada en ese horario.");

        //Conflicto Grupo
        var conflictoGrupo = await _context.Horarios.AnyAsync(h =>
            h.DiaSemana == horario.DiaSemana &&
            h.HoraInicio < horario.HoraFin &&
            horario.HoraInicio < h.HoraFin &&
            h.IdGrupo == horario.IdGrupo);

        if (conflictoGrupo)
            return BadRequest("El grupo ya tiene clase en ese horario.");

        _context.Horarios.Add(horario);
        await _context.SaveChangesAsync();

        return Ok(horario);
    }

    [HttpDelete("{id}")]
    public async Task<IActionResult> Delete(int id)
    {
        var horario = await _context.Horarios.FindAsync(id);

        if (horario == null)
            return NotFound("Horario no encontrado.");

        _context.Horarios.Remove(horario);
        await _context.SaveChangesAsync();

        return Ok("Horario eliminado correctamente.");
    }

    [HttpGet("export/pdf")]
    public async Task<IActionResult> ExportPdf()
    {
        QuestPDF.Settings.License = LicenseType.Community;
        var horarios = await _context.Horarios
            .Include(h => h.Docente)
            .Include(h => h.Asignatura)
            .Include(h => h.Aula)
            .Include(h => h.Grupo)
            .ToListAsync();

        var pdf = Document.Create(container =>
        {
            container.Page(page =>
            {
                page.Margin(20);

                page.Header()
                    .Text("Horario Escolar")
                    .FontSize(20)
                    .Bold()
                    .AlignCenter();

                page.Content().Table(table =>
                {
                    table.ColumnsDefinition(columns =>
                    {
                        columns.RelativeColumn();
                        columns.RelativeColumn();
                        columns.RelativeColumn();
                        columns.RelativeColumn();
                        columns.RelativeColumn();
                        columns.RelativeColumn();
                    });

                    
                    table.Header(header =>
                    {
                        header.Cell().Text("Día").Bold();
                        header.Cell().Text("Hora").Bold();
                        header.Cell().Text("Asignatura").Bold();
                        header.Cell().Text("Docente").Bold();
                        header.Cell().Text("Aula").Bold();
                        header.Cell().Text("Grupo").Bold();
                    });

                    
                    foreach (var h in horarios)
                    {
                        table.Cell().Text(h.DiaSemana);
                        table.Cell().Text($"{h.HoraInicio:hh\\:mm}-{h.HoraFin:hh\\:mm}");
                        table.Cell().Text(h.Asignatura?.Nombre ?? "");
                        table.Cell().Text(h.Docente?.Nombre ?? "");
                        table.Cell().Text(h.Aula?.Nombre ?? "");
                        table.Cell().Text(h.Grupo?.Nombre ?? "");
                    }
                });
            });
        });

        using var stream = new MemoryStream();
        pdf.GeneratePdf(stream);
        stream.Position = 0;

        return File(stream.ToArray(), "application/pdf", "Horario.pdf");
    }

    [HttpGet("export/excel")]
    public async Task<IActionResult> ExportExcel()
    {
        var horarios = await _context.Horarios
            .Include(h => h.Docente)
            .Include(h => h.Asignatura)
            .Include(h => h.Aula)
            .Include(h => h.Grupo)
            .ToListAsync();

        using var workbook = new ClosedXML.Excel.XLWorkbook();
        var ws = workbook.Worksheets.Add("Horario");

        ws.Cell(1, 1).Value = "Día";
        ws.Cell(1, 2).Value = "Hora";
        ws.Cell(1, 3).Value = "Asignatura";
        ws.Cell(1, 4).Value = "Docente";
        ws.Cell(1, 5).Value = "Aula";
        ws.Cell(1, 6).Value = "Grupo";

        int row = 2;

        foreach (var h in horarios)
        {
            ws.Cell(row, 1).Value = h.DiaSemana;
            ws.Cell(row, 2).Value = $"{h.HoraInicio}-{h.HoraFin}";
            ws.Cell(row, 3).Value = h.Asignatura?.Nombre;
            ws.Cell(row, 4).Value = h.Docente?.Nombre;
            ws.Cell(row, 5).Value = h.Aula?.Nombre;
            ws.Cell(row, 6).Value = h.Grupo?.Nombre;
            row++;
        }

        using var ms = new MemoryStream();
        workbook.SaveAs(ms);

        return File(ms.ToArray(),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "Horario.xlsx");
    }
}