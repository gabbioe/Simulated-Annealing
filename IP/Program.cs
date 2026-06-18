using ClosedXML.Excel;
using Microsoft.Office.Interop.Excel;
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using OxyPlot;
using OxyPlot.Axes;
using OxyPlot.Series;
using OxyPlot.WindowsForms;

//using Excel = Microsoft.Office.Interop.Excel;
using System.Windows.Forms;
using OxyPlot.Legends;
using System.Diagnostics;
//using DocumentFormat.OpenXml.Spreadsheet;
//using DocumentFormat.OpenXml.Drawing.Charts;



namespace IP
{
    public class Program
    {
        static void Main(string[] args)
        {
            List<Place> places = Utils.ReadFile("..\\..\\..\\..\\IP_places_data_2025.xlsx");
            //Calcs.DrawPlaces(places, @"..\..\..\testgraph.png");
            
            //Dictionary<int, bool> visited = new Dictionary<int, bool>();
            //Dictionary<int, int> path = new Dictionary<int, int>();

            //Console.WriteLine(places[2]);
            //Calcs.LocalPath(places);

            int startPos = 1;
            int numberOfBuses = 3;
            Place startPlace = places[startPos];
            int timeLimit = 10; //seconds
            //Stopwatch stopwatch = new Stopwatch();
            //List<Place> route = BusRoutePlanner.FindNearestNeighborRoute(places, startPos);
            //stopwatch.Start();
            //List<List<Place>> busRoutes = MultiBusRoutePlanner.FindMultiBusRoutes(places, startPos, numberOfBuses);
            //stopwatch.Stop();
            //var timeTaken = stopwatch.Elapsed;
            //Console.WriteLine("Uztruko: " + timeTaken + " ms");
            //PureBranchAndBoundBusRouter router = new PureBranchAndBoundBusRouter(places, startPos, numberOfBuses, timeLimit);
            SimulatedAnnealingBusRouter sim = new SimulatedAnnealingBusRouter(places, startPos, numberOfBuses);

            List<List<Place>> optimalRoutes = sim.FindRoutes(60);


            System.Windows.Forms.Application.Run(new PlotForm(optimalRoutes, startPlace));
          
            Console.ForegroundColor = ConsoleColor.White;
        }
        private static double CalculateDistance(Place p1, Place p2)
        {
            return Math.Sqrt(Math.Pow(p2.x - p1.x, 2) + Math.Pow(p2.y - p1.y, 2));
        }
    }
    public class PlotForm : Form
    {
        private static readonly OxyColor[] BusColors = {
        OxyColors.Red,    // Bus 1
        OxyColors.Blue,   // Bus 2
        OxyColors.Pink    // Bus 3
    };

        private static readonly MarkerType[] BusMarkers = {
        MarkerType.Circle,     // Autobusas 1
        MarkerType.Triangle,   // Autobusas 2
        MarkerType.Diamond     // Autobusas 3
    };

        public PlotForm(List<List<Place>> busRoutes, Place startingPlace)
        {
            var model = new PlotModel { Title = "Multiple Bus Routes Map", Background = OxyColors.White };
            var xAxis = new LinearAxis()
            {
                Position = AxisPosition.Bottom,
                Title = "X",
                StringFormat = "0",
                MajorGridlineStyle = LineStyle.Solid,
                MinorGridlineStyle = LineStyle.Dot
            };

            var yAxis = new LinearAxis
            {
                Position = AxisPosition.Left,
                Title = "Y",
                StringFormat = "0",
                MajorGridlineStyle = LineStyle.Solid,
                MinorGridlineStyle = LineStyle.Dot
            };

            model.Axes.Add(xAxis);
            model.Axes.Add(yAxis);
            model.IsLegendVisible = true;

            var legend = new OxyPlot.Legends.Legend
            {
                LegendPosition = LegendPosition.RightTop,
                LegendPlacement = LegendPlacement.Outside,
                LegendOrientation = LegendOrientation.Vertical,
                LegendBorderThickness = 1,
                LegendBackground = OxyColor.FromAColor(200, OxyColors.White),
                LegendBorder = OxyColors.Black
            };

            model.Legends.Add(legend);

            var allPlacesSeries = new ScatterSeries
            {
                MarkerType = MarkerType.Circle,
                MarkerFill = OxyColors.Gray,
                MarkerSize = 3,
                Title = "All Places"
            };
            HashSet<long> addedPlaceIds = new HashSet<long>();
            foreach (var route in busRoutes)
            {
                foreach (var place in route)
                {
                    if (!addedPlaceIds.Contains(place.id))
                    {
                        allPlacesSeries.Points.Add(new ScatterPoint(place.x, place.y));
                        addedPlaceIds.Add(place.id);
                    }
                }
            }

            model.Series.Add(allPlacesSeries);

            var startingSeries = new ScatterSeries
            {
                MarkerType = MarkerType.Star,
                MarkerFill = OxyColors.Green,
                MarkerSize = 8,
                Title = "Starting Point"
            };
            startingSeries.Points.Add(new ScatterPoint(startingPlace.x, startingPlace.y));
            model.Series.Add(startingSeries);

            for (int busIndex = 0; busIndex < busRoutes.Count; busIndex++)
            {
                var route = busRoutes[busIndex];
                int busNumber = busIndex + 1;
                var lineSeries = new LineSeries
                {
                    Title = $"Bus {busNumber}",
                    Color = BusColors[busIndex % BusColors.Length],
                    StrokeThickness = 2,
                    MarkerType = BusMarkers[busIndex % BusMarkers.Length],
                    MarkerSize = 5,
                    MarkerFill = BusColors[busIndex % BusColors.Length],
                    MarkerStroke = OxyColors.Black,
                    MarkerStrokeThickness = 1
                };

                foreach (var place in route)
                {
                    lineSeries.Points.Add(new DataPoint(place.x, place.y));
                }

                model.Series.Add(lineSeries);
            }

            var plotView = new PlotView
            {
                Dock = DockStyle.Fill,
                Model = model,
                BackColor = Color.White
            };

            Controls.Add(plotView);

            Text = "Multiple Bus Routes Visualization";
            Size = new Size(1000, 800);

            var export = new PngExporter
            {
                Width = 2000,
                Height = 2000
            };
            model.Background = OxyColors.White;
            export.ExportToFile(model, @"..\..\..\bus_routes.png");
        }

      
       




    }
    public class Place
    {
        public int number;
        public string name;
        public long id;
        public double x;
        public double y;

        public Place()
        {

        }

        public Place(int number, string name, long id, double x, double y)
        {
            this.number = number;
            this.name = name;
            this.id = id;
            this.x = x;
            this.y = y;
        }
        public override string ToString()
        {
            return $"number: {number}\nname: {name}\nid: {id}\nx: {x}\ny: {y}";
        }
    }
    public static class Utils
    {
        public static List<Place> ReadFile(string path)
        {
            List<Place> places = new List<Place>();

            using (var workbook = new XLWorkbook(path))
            {
                var worksheet = workbook.Worksheet(1);
                var range = worksheet.RangeUsed();

                foreach (var row in range.Rows(4, range.RowCount()))
                {
                   
                    int number = row.Cell(1).GetValue<int>();
                    string name = row.Cell(2).GetValue<string>();
                    long id = row.Cell(3).GetValue<long>();
                    string x_s = row.Cell(4).GetValue<string>();
                    string y_s = row.Cell(5).GetValue<string>();
                    //Console.WriteLine("x:" + x_s);
                    double x = row.Cell(4).GetValue<double>();
                    double y = row.Cell(5).GetValue<double>();
                    //long x = ((long)Convert.ToDouble(x_s));
                    //Console.WriteLine("real x:" + x);
                    //Console.WriteLine("double x:" + x_t);
                    //long y = (long)Convert.ToDouble(y_s);
                    Place temp = new Place(number, name, id, x, y);

                    //Console.WriteLine(temp.ToString());
                    places.Add(temp); 


                    //Console.WriteLine();
                }
            }

            return places; 
        }
    }
    public class BusRoutePlanner
    {

        public static List<Place> FindNearestNeighborRoute(List<Place> places, int startingPlaceIndex)
        {
            if (places == null || places.Count == 0)
                throw new ArgumentException("Negali buti tuscia");

            if (startingPlaceIndex < 0 || startingPlaceIndex >= places.Count)
                throw new ArgumentException($"Pradines vietos indeksas turi buti tarp 0 ir {places.Count - 1}");

            List<Place> unvisitedPlaces = new List<Place>(places);
            List<Place> route = new List<Place>();
            Place startingPlace = places[startingPlaceIndex];
            Place currentPlace = startingPlace;
            unvisitedPlaces.RemoveAt(startingPlaceIndex);
            route.Add(currentPlace);
            while (unvisitedPlaces.Count > 0)
            {
                Place closestPlace = FindClosestPlace(currentPlace, unvisitedPlaces);

                route.Add(closestPlace);
                unvisitedPlaces.Remove(closestPlace);

                currentPlace = closestPlace;
            }

            if (!IsEqual(route[route.Count - 1], startingPlace))
            {
                route.Add(startingPlace);
            }

            return route;
        }

        private static bool IsEqual(Place p1, Place p2)
        {
            return p1.id == p2.id;
        }

        private static Place FindClosestPlace(Place currentPlace, List<Place> places)
        {
            if (places.Count == 0)
                throw new ArgumentException("Negali buti tuscias vietu sarasas");

            double minDistance = double.MaxValue;
            Place closestPlace = null;

            foreach (Place place in places)
            {
                double distance = CalculateDistance(currentPlace, place);
                if (distance < minDistance)
                {
                    minDistance = distance;
                    closestPlace = place;
                }
            }

            return closestPlace;
        }
        private static double CalculateDistance(Place p1, Place p2)
        {
            return Math.Sqrt(Math.Pow(p2.x - p1.x, 2) + Math.Pow(p2.y - p1.y, 2));
        }
    }
    public class MultiBusRoutePlanner
    {
        public static List<List<Place>> FindMultiBusRoutes(List<Place> places, int startingPlaceIndex, int numberOfBuses)
        {
            if (places == null || places.Count == 0)
                throw new ArgumentException("Vietu sarasas negali buti tuscias");

            if (startingPlaceIndex < 0 || startingPlaceIndex >= places.Count)
                throw new ArgumentException($"Pradines vietos indeksas turi buti tarp 0 ir {places.Count - 1}");

            if (numberOfBuses <= 0)
                throw new ArgumentException("Skaicius autobusu turi buti didesnis nei 0");

            HashSet<long> visitedPlaceIds = new HashSet<long>();
            List<List<Place>> busRoutes = new List<List<Place>>();

            Place startingPlace = places[startingPlaceIndex];

            visitedPlaceIds.Add(startingPlace.id);

            List<Place> currentPositions = new List<Place>();

            for (int i = 0; i < numberOfBuses; i++)
            {
                busRoutes.Add(new List<Place> { startingPlace });
                currentPositions.Add(startingPlace);
            }

            bool[] busesFinished = new bool[numberOfBuses];

            while (visitedPlaceIds.Count < places.Count || !busesFinished.All(finished => finished))
            {
                for (int busIndex = 0; busIndex < numberOfBuses; busIndex++)
                {
                    if (busesFinished[busIndex])
                        continue;

                    Place currentPlace = currentPositions[busIndex];
                    Place nextPlace = FindClosestUnvisitedPlace(currentPlace, places, visitedPlaceIds, startingPlace);

                    if (nextPlace == null && !IsEqual(currentPlace, startingPlace))
                    {
                        nextPlace = startingPlace;
                    }

                    if (nextPlace != null)
                    {
                        busRoutes[busIndex].Add(nextPlace);
                        currentPositions[busIndex] = nextPlace;

                        if (!IsEqual(nextPlace, startingPlace))
                        {
                            visitedPlaceIds.Add(nextPlace.id);
                        }

                        if (IsEqual(nextPlace, startingPlace) && busRoutes[busIndex].Count > 1)
                        {
                            busesFinished[busIndex] = true;
                        }
                    }
                    else
                    {
                        busesFinished[busIndex] = true;
                    }
                }

                if (busesFinished.All(finished => finished) || visitedPlaceIds.Count >= places.Count)
                {
                    for (int busIndex = 0; busIndex < numberOfBuses; busIndex++)
                    {
                        if (!busesFinished[busIndex])
                        {
                            Place lastPlace = busRoutes[busIndex].Last();
                            if (!IsEqual(lastPlace, startingPlace))
                            {
                                busRoutes[busIndex].Add(startingPlace);
                            }
                            busesFinished[busIndex] = true;
                        }
                    }
                    break;
                }
            }

            return busRoutes;
        }


        private static Place FindClosestUnvisitedPlace(Place currentPlace, List<Place> allPlaces,
                                                      HashSet<long> visitedPlaceIds, Place startingPlace)
        {
            double minDistance = double.MaxValue;
            Place closestPlace = null;

            foreach (Place place in allPlaces)
            {
                if (visitedPlaceIds.Contains(place.id) && !IsEqual(place, startingPlace))
                    continue;

                double distance = CalculateDistance(currentPlace, place);

                if (distance == 0)
                    continue;

                if (distance < minDistance)
                {
                    minDistance = distance;
                    closestPlace = place;
                }
            }

            if (IsEqual(closestPlace, startingPlace) && visitedPlaceIds.Count < allPlaces.Count)
            {
                int unvisitedCount = allPlaces.Count(p => !visitedPlaceIds.Contains(p.id) && !IsEqual(p, startingPlace));

                if (unvisitedCount > 0)
                {
                    minDistance = double.MaxValue;
                    foreach (Place place in allPlaces)
                    {
                        if (!visitedPlaceIds.Contains(place.id) && !IsEqual(place, startingPlace))
                        {
                            double distance = CalculateDistance(currentPlace, place);
                            if (distance < minDistance)
                            {
                                minDistance = distance;
                                closestPlace = place;
                            }
                        }
                    }
                }
            }

            return closestPlace;
        }

        private static double CalculateDistance(Place p1, Place p2)
        {
            return Math.Sqrt(Math.Pow(p2.x - p1.x, 2) + Math.Pow(p2.y - p1.y, 2));
        }

        private static bool IsEqual(Place p1, Place p2)
        {
            if (p1 == null || p2 == null)
                return false;
            return p1.id == p2.id;
        }
    }
    public class PureBranchAndBoundBusRouter
    {
        private List<Place> places;
        private int numberOfBuses;
        private Place startingPlace;
        private double bestSolutionCost;
        private List<List<Place>> bestSolution;
        private double[,] distanceMatrix;

       
        private int nodesExplored = 0;
        private int maxPlacesVisited = 0;
        private int maxDepthReached = 0;
        private Stopwatch stopwatch = new Stopwatch();
        private TimeSpan timeLimit;
        private bool searchComplete = false; 

        public PureBranchAndBoundBusRouter(List<Place> places, int startingPlaceIndex, int numberOfBuses, int timeLimitSeconds)
        {
            this.places = places;
            this.numberOfBuses = numberOfBuses;
            this.startingPlace = places[startingPlaceIndex];
            this.bestSolutionCost = double.MaxValue; 
            this.bestSolution = null;
            this.timeLimit = TimeSpan.FromSeconds(timeLimitSeconds);
         
            
            PrecomputeDistanceMatrix();

            Console.WriteLine($"Limitas: {timeLimitSeconds} s");
        } 

        private void PrecomputeDistanceMatrix()
        {
            int n = places.Count;
            distanceMatrix = new double[n, n];

            for (int i = 0; i < n; i++)
            {
                for (int j = 0; j < n; j++)
                {
                    distanceMatrix[i, j] = CalculateDistance(places[i], places[j]);
                }
            }
        }

        private double CalculateDistance(Place p1, Place p2)
        {
            return Math.Sqrt(Math.Pow(p2.x - p1.x, 2) + Math.Pow(p2.y - p1.y, 2));
        }

        public List<List<Place>> FindOptimalRoutes()
        {
            stopwatch.Start();
            Console.WriteLine("Pradedame");

            HashSet<long> visitedPlaceIds = new HashSet<long>();
            visitedPlaceIds.Add(startingPlace.id);

            List<List<Place>> currentRoutes = new List<List<Place>>();
            for (int i = 0; i < numberOfBuses; i++)
            {
                currentRoutes.Add(new List<Place> { startingPlace });
            }

            List<Place> currentPositions = Enumerable.Repeat(startingPlace, numberOfBuses).ToList();

            double currentCost = 0;

            BranchAndBound(currentRoutes, currentPositions, visitedPlaceIds, currentCost, 0, 0);

            stopwatch.Stop();

            Console.WriteLine("\nApibendrinimas paieskos:");
            Console.WriteLine($"Laikas: {stopwatch.Elapsed.TotalSeconds:F2} seconds");
            Console.WriteLine($"Mazgai: {nodesExplored:N0}");
            Console.WriteLine($"Maksimalus gylis: {maxDepthReached}");
            Console.WriteLine($"Maksimalus aplankytu vietu skaicius: {maxPlacesVisited}");
            Console.WriteLine($"Paieska atlikta optimaliai: {searchComplete}");

            if (bestSolution != null)
            {
                Console.WriteLine($"Geriausia kaina: {bestSolutionCost:F2}");

                HashSet<long> uniquePlacesVisited = new HashSet<long>();
                foreach (var route in bestSolution)
                {
                    foreach (var place in route)
                    {
                        uniquePlacesVisited.Add(place.id);
                    }
                }
                Console.WriteLine($"Vietos aplankytos geriausu atveju: {uniquePlacesVisited.Count} is {places.Count}");
            }
            else
            {
                Console.WriteLine("Laiko ribose nebuvo surastas optimalus sprendimas.");
            }

            return bestSolution;
        }

        private void BranchAndBound(List<List<Place>> currentRoutes, List<Place> currentPositions, HashSet<long> visitedPlaceIds, double currentCost, int busIndex, int depth)
        {

            if (stopwatch.Elapsed > timeLimit)
                return;

            nodesExplored++;
            if (depth > maxDepthReached)
            {
                maxDepthReached = depth;
                if (depth % 5 == 0) 
                    Console.WriteLine($"Naujas gylis: {depth}. Laikas: {stopwatch.Elapsed.TotalSeconds:F2}s");
            }

            if (nodesExplored % 10000 == 0)
            {
                Console.WriteLine($"Apieskoti {nodesExplored:N0} mazgai. Dabartinis gylis: {depth}. Aplankytu vietu: {visitedPlaceIds.Count}. Laikas: {stopwatch.Elapsed.TotalSeconds:F2}s");
            }

            if (visitedPlaceIds.Count > maxPlacesVisited)
            {
                maxPlacesVisited = visitedPlaceIds.Count;
                Console.WriteLine($"Naujas rekordas: {maxPlacesVisited} vietu aplankytu gylyje {depth}. Laikas: {stopwatch.Elapsed.TotalSeconds:F2}s");
            }

            if (bestSolution != null && currentCost >= bestSolutionCost)
            {
                if (nodesExplored % 100000 == 0)
                    Console.WriteLine($"Nukerstos sakos gylyje {depth} - kaina {currentCost:F2} >= geriausia {bestSolutionCost:F2}");
                return;
            }

            if (visitedPlaceIds.Count == places.Count)
            {
                double finalCost = currentCost;

                Console.WriteLine($"Vietu aplankytu {visitedPlaceIds.Count} yra {places.Count}");
                Console.WriteLine("Dalis aplankytu vietu:");
                int count = 0;
                foreach (long id in visitedPlaceIds.Take(5))
                {
                    Console.WriteLine($"  - ID: {id}");
                    count++;
                }

                List<List<Place>> completedRoutes = new List<List<Place>>();

                for (int i = 0; i < numberOfBuses; i++)
                {
                    List<Place> busRoute = new List<Place>(currentRoutes[i]);
                    Place currentPosition = currentPositions[i];

                    if (currentPosition.id != startingPlace.id)
                    {
                        int placeIndex = places.IndexOf(currentPosition);
                        int startPlaceIndex = places.IndexOf(startingPlace);
                        finalCost += distanceMatrix[placeIndex, startPlaceIndex];
                        busRoute.Add(startingPlace);
                    }

                    completedRoutes.Add(busRoute);
                }

                if (bestSolution == null || finalCost < bestSolutionCost)
                {
                    double improvement = bestSolution == null ? 0 : bestSolutionCost - finalCost;
                    bestSolutionCost = finalCost;
                    bestSolution = completedRoutes;

                    Console.WriteLine($"Sprendimas su kaina: {bestSolutionCost:F2}" +
                                     (improvement > 0 ? $" (patobulintas  {improvement:F2})" : "") +
                                     $" laikas: {stopwatch.Elapsed.TotalSeconds:F2}s");

                    for (int i = 0; i < bestSolution.Count; i++)
                    {
                        Console.WriteLine($"Autobusas {i + 1} Kelias: {bestSolution[i].Count} sustojimu");
                    }
                }
                return;
            }

            if (stopwatch.Elapsed > timeLimit)
                return;

            int nextBusIndex = busIndex % numberOfBuses;

            Place currentBusPosition = currentPositions[nextBusIndex];
            int currentBusPositionIndex = places.IndexOf(currentBusPosition);

            var candidatePlaces = places
                .Where(p => !visitedPlaceIds.Contains(p.id))
                .ToList(); 

            candidatePlaces = candidatePlaces
                .Select(p => new {
                    Place = p,
                    Distance = distanceMatrix[currentBusPositionIndex, places.IndexOf(p)]
                })
                .OrderBy(x => x.Distance)
                .Select(x => x.Place)
                .ToList();

            if (candidatePlaces.Count == 0)
            {
                if (visitedPlaceIds.Count < places.Count)
                {
                    BranchAndBound(currentRoutes, currentPositions, visitedPlaceIds, currentCost, busIndex + 1, depth);
                }
                return;
            }

            if (depth < 3 || nodesExplored % 100000 == 0)
            {
                Console.WriteLine($"Issisakojimas gylyje {depth}: Su {candidatePlaces.Count} kandidatais.");
            }
            foreach (Place candidatePlace in candidatePlaces)
            {
                if (stopwatch.Elapsed > timeLimit)
                    return;

                double additionalCost = distanceMatrix[currentBusPositionIndex, places.IndexOf(candidatePlace)];

                if (bestSolution != null && currentCost + additionalCost >= bestSolutionCost)
                    continue;

                HashSet<long> newVisitedPlaceIds = new HashSet<long>(visitedPlaceIds);
                newVisitedPlaceIds.Add(candidatePlace.id);

                List<Place> newPositions = new List<Place>(currentPositions);
                newPositions[nextBusIndex] = candidatePlace;

                List<List<Place>> newRoutes = new List<List<Place>>();
                for (int j = 0; j < numberOfBuses; j++)
                {
                    if (j == nextBusIndex)
                    {
                        List<Place> newRoute = new List<Place>(currentRoutes[j]);
                        newRoute.Add(candidatePlace);
                        newRoutes.Add(newRoute);
                    }
                    else
                    {
                        newRoutes.Add(new List<Place>(currentRoutes[j]));
                    }
                }

                double newCost = currentCost + additionalCost;

                double lowerBound = CalculateLowerBound(newRoutes, newPositions, newVisitedPlaceIds, newCost);

                if (bestSolution == null || lowerBound < bestSolutionCost)
                {
                    BranchAndBound(newRoutes, newPositions, newVisitedPlaceIds, newCost, busIndex + 1, depth + 1);

                    if (stopwatch.Elapsed > timeLimit)
                        return;
                }
                else
                {
                    if (nodesExplored % 100000 == 0)
                        Console.WriteLine($"Nukersta del apatinio rezio saka {depth} - rezis {lowerBound:F2} >= geriausias {bestSolutionCost:F2}");
                }
            }


            if (depth == 0 && stopwatch.Elapsed <= timeLimit)
            {
                Console.WriteLine("Visas medis apieskotas - sprendimas optimalus");
                searchComplete = true;
            }
        }

        private double CalculateLowerBound(
            List<List<Place>> currentRoutes,
            List<Place> currentPositions,
            HashSet<long> visitedPlaceIds,
            double currentCost)
        {
            double lowerBound = currentCost;

            if (visitedPlaceIds.Count < places.Count)
            {
                double minTotalDistanceToUnvisited = 0;
                int unvisitedCount = 0;

                foreach (Place place in places)
                {
                    if (!visitedPlaceIds.Contains(place.id))
                    {
                        unvisitedCount++;
                        double minDistanceToPlace = double.MaxValue;
                        int placeIndex = places.IndexOf(place);

                        for (int i = 0; i < numberOfBuses; i++)
                        {
                            int busPositionIndex = places.IndexOf(currentPositions[i]);
                            double distance = distanceMatrix[busPositionIndex, placeIndex];
                            minDistanceToPlace = Math.Min(minDistanceToPlace, distance);
                        }

                        minTotalDistanceToUnvisited += minDistanceToPlace;
                    }
                }

                lowerBound += minTotalDistanceToUnvisited / Math.Min(numberOfBuses, unvisitedCount);
            }

            double minReturnCost = 0;
            for (int i = 0; i < numberOfBuses; i++)
            {
                if (currentPositions[i].id != startingPlace.id)
                {
                    int busPositionIndex = places.IndexOf(currentPositions[i]);
                    int startPlaceIndex = places.IndexOf(startingPlace);
                    minReturnCost += distanceMatrix[busPositionIndex, startPlaceIndex];
                }
            }

            lowerBound += minReturnCost;

            return lowerBound * 0.9;
        }
    }

    public class SimulatedAnnealingBusRouter
    {
        private List<Place> places;
        private int numberOfBuses;
        private Place startingPlace;
        private double[,] distanceMatrix;
        private Random random = new Random();

        private double startTemperature = 10000;
        private double coolingRate = 0.99;
        private int innerLoopMultiplier = 5; 
        private int maxIterations = 5000;
        private int maxNoImprovementIterations = 500;
        private bool useReheating = true;
        private int reheatAfterIterations;
        private double reheatFactor = 0.5;

        private Stopwatch stopwatch = new Stopwatch();

        public SimulatedAnnealingBusRouter(List<Place> places, int startingPlaceIndex, int numberOfBuses)
        {
            this.places = places;
            this.numberOfBuses = numberOfBuses;
            this.startingPlace = places[startingPlaceIndex];

            PrecomputeDistanceMatrix();
        }

        private void PrecomputeDistanceMatrix()
        {
            int n = places.Count;
            distanceMatrix = new double[n, n];

            for (int i = 0; i < n; i++)
            {
                for (int j = 0; j < n; j++)
                {
                    distanceMatrix[i, j] = Math.Sqrt(Math.Pow(places[j].x - places[i].x, 2) +
                                                    Math.Pow(places[j].y - places[i].y, 2));
                }
            }
        }

        private void ConfigureParameters(int timeLimitSeconds)
        {
            double timeScaleFactor = timeLimitSeconds / 10.0;
            startTemperature *= Math.Min(1.5, Math.Sqrt(timeScaleFactor));
            coolingRate = Math.Min(0.9995, 1.0 - ((1.0 - coolingRate) / Math.Sqrt(timeScaleFactor)));

            int innerLoopIterations = (int)(places.Count * innerLoopMultiplier * Math.Sqrt(timeScaleFactor));
            maxIterations = (int)(maxIterations * timeScaleFactor);
            maxNoImprovementIterations = (int)(maxNoImprovementIterations * timeScaleFactor);

            reheatAfterIterations = maxNoImprovementIterations / 2;

            Console.WriteLine($"Limitas {timeLimitSeconds}s: temperatura={startTemperature:F0}, " +
                             $"saldymas={coolingRate:F6}, vidines iteracijos={innerLoopIterations}, " +
                             $"max iteracijos={maxIterations}, jokiu pagerejimu={maxNoImprovementIterations}");
        }

        public List<List<Place>> FindRoutes(int timeLimitSeconds = 60)
        {
            ConfigureParameters(timeLimitSeconds);

            TimeSpan timeLimit = TimeSpan.FromSeconds(timeLimitSeconds);
            stopwatch.Start();

            int numInitialSolutions = Math.Max(1, Math.Min(10, timeLimitSeconds / 10));
            List<List<Place>> currentSolution = CreateBestInitialSolution(numInitialSolutions);
            double currentCost = CalculateTotalDistance(currentSolution);

            Console.WriteLine($"Pradine kaina: {currentCost:F2}");

            List<List<Place>> bestSolution = DeepCopy(currentSolution);
            double bestCost = currentCost;

            double temperature = startTemperature;
            double initialTemperature = temperature;
            int iteration = 0;
            int noImprovementCount = 0;

            while (iteration < maxIterations && temperature > 0.1 &&
                   stopwatch.Elapsed < timeLimit && noImprovementCount < maxNoImprovementIterations)
            {
                if (useReheating && noImprovementCount > reheatAfterIterations)
                {
                    temperature = initialTemperature * reheatFactor;
                    Console.WriteLine($"Keliama iki temperaturos {temperature:F2}");
                    noImprovementCount = 0;
                }
                int currentInnerIterations = (int)(places.Count * innerLoopMultiplier);
                for (int inner = 0; inner < currentInnerIterations && stopwatch.Elapsed < timeLimit; inner++)
                {
                    List<List<Place>> neighbor = GenerateNeighbor(currentSolution);
                    double neighborCost = CalculateTotalDistance(neighbor);

                    double delta = neighborCost - currentCost;
                    bool accept = delta < 0 || (random.NextDouble() < Math.Exp(-delta / temperature));

                    if (accept)
                    {
                        currentSolution = neighbor;
                        currentCost = neighborCost;

                        if (currentCost < bestCost)
                        {
                            bestSolution = DeepCopy(currentSolution);
                            bestCost = currentCost;
                            noImprovementCount = 0;

                            Console.WriteLine($"Naujas geriausias: {bestCost:F2} laikas: {stopwatch.Elapsed.TotalSeconds:F2}s");
                        }
                    }
                }
                noImprovementCount++;
                temperature *= coolingRate;
                iteration++;

                if (iteration % 100 == 0)
                {
                    Console.WriteLine($"Iteracija: {iteration}, Temperatura: {temperature:F2}, Kaina: {bestCost:F2}");
                }
            }

            if (stopwatch.Elapsed.TotalSeconds < timeLimitSeconds * 0.95)
            {
                List<List<Place>> improvedBest = IntensifyBestSolution(bestSolution, timeLimit);
                double improvedCost = CalculateTotalDistance(improvedBest);

                if (improvedCost < bestCost)
                {
                    bestSolution = improvedBest;
                    bestCost = improvedCost;
                }
            }

            stopwatch.Stop();
            Console.WriteLine($"Geriausia kaina: {bestCost:F2}, Laikas: {stopwatch.Elapsed.TotalSeconds:F2}s");

            return bestSolution;
        }

        private List<List<Place>> CreateBestInitialSolution(int numTrials)
        {
            List<List<Place>> bestInitial = null;
            double bestInitialCost = double.MaxValue;

            for (int i = 0; i < numTrials; i++)
            {
                List<List<Place>> candidate = random.Next(2) == 0 ?
                    CreateNearestNeighborSolution() : CreateRandomSolution();
                double cost = CalculateTotalDistance(candidate);

                if (cost < bestInitialCost)
                {
                    bestInitial = candidate;
                    bestInitialCost = cost;
                }
            }

            return bestInitial;
        }

        private List<List<Place>> CreateRandomSolution()
        {
            List<Place> placesToAssign = places.Where(p => p.id != startingPlace.id)
                                              .OrderBy(x => random.Next()).ToList();

            List<List<Place>> solution = new List<List<Place>>();
            for (int i = 0; i < numberOfBuses; i++)
            {
                solution.Add(new List<Place> { startingPlace });
            }

            int placeIndex = 0;
            int placesPerBus = placesToAssign.Count / numberOfBuses;
            int remainingPlaces = placesToAssign.Count % numberOfBuses;

            for (int busIndex = 0; busIndex < numberOfBuses; busIndex++)
            {
                int placesToAdd = placesPerBus + (busIndex < remainingPlaces ? 1 : 0);

                for (int j = 0; j < placesToAdd && placeIndex < placesToAssign.Count; j++)
                {
                    solution[busIndex].Add(placesToAssign[placeIndex++]);
                }

                solution[busIndex].Add(startingPlace);
            }

            return solution;
        }

        private List<List<Place>> CreateNearestNeighborSolution()
        {
            List<List<Place>> solution = new List<List<Place>>();
            for (int i = 0; i < numberOfBuses; i++)
                solution.Add(new List<Place> { startingPlace });

            HashSet<long> visitedPlaceIds = new HashSet<long> { startingPlace.id };
            int currentBus = 0;

            while (visitedPlaceIds.Count < places.Count)
            {
                Place lastPlace = solution[currentBus].Last();
                int lastPlaceIndex = places.IndexOf(lastPlace);

                Place nearestPlace = null;
                double minDistance = double.MaxValue;

                foreach (Place place in places)
                {
                    if (!visitedPlaceIds.Contains(place.id))
                    {
                        int placeIndex = places.IndexOf(place);
                        double distance = distanceMatrix[lastPlaceIndex, placeIndex];

                        if (distance < minDistance)
                        {
                            minDistance = distance;
                            nearestPlace = place;
                        }
                    }
                }

                if (nearestPlace != null)
                {
                    solution[currentBus].Add(nearestPlace);
                    visitedPlaceIds.Add(nearestPlace.id);
                }

                currentBus = (currentBus + 1) % numberOfBuses;
            }

            for (int i = 0; i < numberOfBuses; i++)
                if (solution[i].Last().id != startingPlace.id)
                    solution[i].Add(startingPlace);

            return solution;
        }

        private List<List<Place>> GenerateNeighbor(List<List<Place>> solution)
        {
            List<List<Place>> neighbor = DeepCopy(solution);
            int moveType = random.Next(4); 

            switch (moveType)
            {
                case 0: SwapWithinRoute(neighbor); break;
                case 1: MovePlaceBetweenRoutes(neighbor); break;
                case 2: SwapBetweenRoutes(neighbor); break;
                case 3: ReverseSegment(neighbor); break;
            }

            return neighbor;
        }

 
        private void SwapWithinRoute(List<List<Place>> solution)
        {
            List<int> eligibleRoutes = Enumerable.Range(0, solution.Count)
                                                .Where(i => solution[i].Count >= 4).ToList();
            if (eligibleRoutes.Count == 0) return;

            int routeIndex = eligibleRoutes[random.Next(eligibleRoutes.Count)];
            List<Place> route = solution[routeIndex];

            int pos1 = random.Next(1, route.Count - 1);
            int pos2 = random.Next(1, route.Count - 1);
            while (pos2 == pos1) pos2 = random.Next(1, route.Count - 1);

            Place temp = route[pos1];
            route[pos1] = route[pos2];
            route[pos2] = temp;
        }

        private void MovePlaceBetweenRoutes(List<List<Place>> solution)
        {
            List<int> sourceRoutes = Enumerable.Range(0, solution.Count)
                                              .Where(i => solution[i].Count >= 3).ToList();
            if (sourceRoutes.Count == 0) return;

            int sourceRouteIndex = sourceRoutes[random.Next(sourceRoutes.Count)];
            int destRouteIndex = random.Next(solution.Count);
            while (destRouteIndex == sourceRouteIndex)
                destRouteIndex = random.Next(solution.Count);

            int sourcePos = random.Next(1, solution[sourceRouteIndex].Count - 1);
            Place placeToMove = solution[sourceRouteIndex][sourcePos];

            solution[sourceRouteIndex].RemoveAt(sourcePos);
            solution[destRouteIndex].Insert(
                random.Next(1, solution[destRouteIndex].Count), placeToMove);
        }

        private void SwapBetweenRoutes(List<List<Place>> solution)
        {
            List<int> eligibleRoutes = Enumerable.Range(0, solution.Count)
                                                .Where(i => solution[i].Count >= 3).ToList();
            if (eligibleRoutes.Count < 2) return;

            int routeIndex1 = eligibleRoutes[random.Next(eligibleRoutes.Count)];
            int routeIndex2 = eligibleRoutes[random.Next(eligibleRoutes.Count)];
            while (routeIndex2 == routeIndex1)
                routeIndex2 = eligibleRoutes[random.Next(eligibleRoutes.Count)];

            int pos1 = random.Next(1, solution[routeIndex1].Count - 1);
            int pos2 = random.Next(1, solution[routeIndex2].Count - 1);

            Place temp = solution[routeIndex1][pos1];
            solution[routeIndex1][pos1] = solution[routeIndex2][pos2];
            solution[routeIndex2][pos2] = temp;
        }

        private void ReverseSegment(List<List<Place>> solution)
        {
            List<int> eligibleRoutes = Enumerable.Range(0, solution.Count)
                                                .Where(i => solution[i].Count >= 5).ToList();
            if (eligibleRoutes.Count == 0) return;

            int routeIndex = eligibleRoutes[random.Next(eligibleRoutes.Count)];
            List<Place> route = solution[routeIndex];

            int start = random.Next(1, route.Count - 3);
            int length = random.Next(2, Math.Min(4, route.Count - start - 1));

            int end = start + length - 1;
            while (start < end)
            {
                Place temp = route[start];
                route[start] = route[end];
                route[end] = temp;
                start++; end--;
            }
        }

        private List<List<Place>> IntensifyBestSolution(List<List<Place>> solution, TimeSpan timeLimit)
        {
            List<List<Place>> result = DeepCopy(solution);
            double resultCost = CalculateTotalDistance(result);
            bool improved;

            do
            {
                improved = false;
                if (stopwatch.Elapsed > timeLimit.Subtract(TimeSpan.FromSeconds(1))) break;

                for (int routeIndex = 0; routeIndex < result.Count; routeIndex++)
                {
                    if (result[routeIndex].Count < 4) continue; 

                    for (int i = 1; i < result[routeIndex].Count - 2; i++)
                    {
                        for (int j = i + 1; j < result[routeIndex].Count - 1; j++)
                        {
                            if (stopwatch.Elapsed > timeLimit.Subtract(TimeSpan.FromSeconds(1)))
                                return result;

                            List<List<Place>> candidateSolution = DeepCopy(result);
                            List<Place> route = candidateSolution[routeIndex];

                            int left = i, right = j;
                            while (left < right)
                            {
                                Place temp = route[left];
                                route[left] = route[right];
                                route[right] = temp;
                                left++; right--;
                            }

                            double candidateCost = CalculateTotalDistance(candidateSolution);
                            if (candidateCost < resultCost)
                            {
                                result = candidateSolution;
                                resultCost = candidateCost;
                                improved = true;
                                break;
                            }
                        }
                        if (improved) break;
                    }
                    if (improved) break;
                }
            } while (improved && stopwatch.Elapsed < timeLimit.Subtract(TimeSpan.FromSeconds(1)));

            return result;
        }

        private List<List<Place>> DeepCopy(List<List<Place>> original)
        {
            List<List<Place>> copy = new List<List<Place>>();
            foreach (var route in original)
                copy.Add(new List<Place>(route));
            return copy;
        }

        private double CalculateTotalDistance(List<List<Place>> solution)
        {
            double totalDistance = 0;

            foreach (var route in solution)
            {
                for (int i = 0; i < route.Count - 1; i++)
                {
                    int fromIndex = places.IndexOf(route[i]);
                    int toIndex = places.IndexOf(route[i + 1]);
                    totalDistance += distanceMatrix[fromIndex, toIndex];
                }
            }

            return totalDistance;
        }
    }
}
