namespace EplanExcelAutomation
{


    public static class EplanActionRunner
    {
        public static void Run(string action, Dictionary<string, string> parameters)
        {
            ActionCallingContext context = new ActionCallingContext();
            if (parameters != null)
                foreach (KeyValuePair<string, string> p in parameters)
                    context.AddParameter(p.Key, p.Value);
            if (!new CommandLineInterpreter().Execute(action, context))
                throw new Exception("EPLAN action failed: " + action);
        }

        public static void SetProjectProperty(string id, string index, string value)
        {
            var p = new Dictionary<string, string>();
            p.Add("PropertyId", id);
            p.Add("PropertyIndex", index);
            p.Add("PropertyValue", value);
            Run("XEsSetProjectPropertyAction", p);
        }
    }
}
