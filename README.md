# Excel dataset generator

An ASP.NET Core project that creates an Excel dataset using ClosedXML. It opens the included workbook template, fills rows with values and formulas, and writes normalized sheets for the ranges 0 to 1 and -1 to 1. The controller returns the result as `dataset.xlsx`.

## How it is organized

- [`ExcelUnivWork1/ExcelService.cs`](ExcelUnivWork1/ExcelService.cs) fills the workbook.
- [`ExcelUnivWork1/Controllers/WeatherForecastController.cs`](ExcelUnivWork1/Controllers/WeatherForecastController.cs) exposes the HTTP endpoint, `PUT /WeatherForecast`.
- [`ExcelUnivWork1/dataset-example.xlsx`](ExcelUnivWork1/dataset-example.xlsx) is the workbook template.

## Run locally

The project targets .NET Core 3.1, and [`global.json`](global.json) requests SDK 3.1.101. Open [`ExcelUnivWork1.sln`](ExcelUnivWork1.sln) in Visual Studio or run from the project directory:

```sh
cd ExcelUnivWork1
dotnet restore
dotnet run
```

The app configures Swagger at `/swagger`. The generated workbook is large: the service loops over 125,000 rows. This older project and its setup have not been retested recently.
